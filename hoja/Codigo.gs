/**
 * CLK · Proton Vzla — conector de la hoja de Google.
 *
 * Esta hoja es la base única del catálogo:
 *   Productos  → precios, existencia, agotados y nuevos (el catálogo lee de aquí)
 *   Promos     → promociones con fecha de inicio y de cierre
 *   Pedidos    → se llena sola con cada pedido que sale de la web
 *   Clientes   → resumen automático por cliente (fórmula)
 *   Seguidores → una fila por semana
 *   Config     → clave, número de WhatsApp, día cero y comisión
 *
 * Instalación (una sola vez): ver hoja/INSTALAR.md del repositorio.
 */

const VERSION = 7;
const HOJA_ID = "11AzGCFZKFkl5CNPr83j-xrElY11hkCnatMK8320U2W8";   // hoja "CLK · Proton Vzla · Pedidos y catálogo"
const libro_ = () => SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(HOJA_ID);
const T = {
  productos: "Productos", promos: "Promos", pedidos: "Pedidos",
  clientes: "Clientes", seguidores: "Seguidores", config: "Config",
  usuarios: "Usuarios", historial: "Historial", vendedores: "Vendedores"
};
const COLS = {
  productos: ["SKU","Código","Categoría","Tipo","Ref","Mayor","Gran Mayor","Detal","Existencia","Agotado","Nuevo","Descripción","Foto","Visible"],
  promos: ["Título","Texto","Desde","Hasta","SKUs","Etiqueta","Activa"],
  pedidos: ["Fecha","N.º pedido","Vendedor","Red","Cerrado por","Lista","Tienda","RIF/CI","Ciudad","Entrega","Dirección o agencia","Correo","Productos","Unidades","Total USD","Estado","Cobrado USD","Notas","Detalle","Teléfono","Última edición"],
  seguidores: ["Fecha","Instagram","TikTok","Facebook","Nota"]
};
const ESTADOS = ["Pendiente","Cobrado","No concretado"];

/* ================= Instalación ================= */

function instalar() {
  const ss = libro_();
  const hoja = (n) => ss.getSheetByName(n) || ss.insertSheet(n);
  const cab = (sh, cols) => {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold").setBackground("#111418").setFontColor("#ffffff");
    sh.setFrozenRows(1);
  };

  // Productos
  const pr = hoja(T.productos);
  if (pr.getLastRow() < 2) {
    cab(pr, COLS.productos);
    pr.getRange(2, 1, PRODUCTOS_INICIALES.length, COLS.productos.length).setValues(PRODUCTOS_INICIALES);
    pr.getRange("F2:I").setNumberFormat("0.00");
    pr.getRange("I2:I").setNumberFormat("0");
    pr.getRange("J2:K").insertCheckboxes();
    pr.getRange("N2:N" + (PRODUCTOS_INICIALES.length + 1)).insertCheckboxes().check();
    pr.autoResizeColumns(1, COLS.productos.length);
  }

  // Promos
  const po = hoja(T.promos);
  if (po.getLastRow() < 1) {
    cab(po, COLS.promos);
    po.appendRow(["Semana del cable TS1", "Ejemplo de promo programada. Cambia el texto por la oferta real.", "2026-12-08", "2026-12-21", "ts1-tc, ts1-iph, ts1-v8", "En promo", true]);
    po.getRange("C2:D").setNumberFormat("yyyy-mm-dd");
    po.getRange("G2:G").insertCheckboxes();
  }

  // Pedidos
  const pe = hoja(T.pedidos);
  if (pe.getLastRow() < 1) {
    cab(pe, COLS.pedidos);
    pe.getRange("A2:A").setNumberFormat("yyyy-mm-dd hh:mm");
    pe.getRange("O2:O").setNumberFormat("0.00");
    pe.getRange("Q2:Q").setNumberFormat("0.00");
    const regla = SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).build();
    pe.getRange("P2:P").setDataValidation(regla);
    pe.hideColumns(19);
    pe.getRange("T2:T").setNumberFormat("@");
    pe.getRange("U2:U").setNumberFormat("yyyy-mm-dd hh:mm");
    pe.setColumnWidth(13, 320);
  }

  // Seguidores
  const se = hoja(T.seguidores);
  if (se.getLastRow() < 1) {
    cab(se, COLS.seguidores);
    se.appendRow([new Date(2026, 11, 17, 16, 34), 273, "", "", "Día cero: leído en el perfil público de @protonvzla"]);
    se.getRange("A2:A").setNumberFormat("yyyy-mm-dd");
  }

  // Clientes (fórmula: se calcula sola desde Pedidos, sin contar los no concretados)
  const cl = hoja(T.clientes);
  if (cl.getLastRow() < 1) {
    cl.getRange("A1").setFormula(
      "=QUERY(Pedidos!A2:Q, \"select H, max(G), max(I), count(B), sum(O), min(A), max(A) where B is not null and P <> 'No concretado' group by H order by sum(O) desc label H 'RIF/CI', max(G) 'Tienda', max(I) 'Ciudad', count(B) 'Pedidos', sum(O) 'Total USD', min(A) 'Primer pedido', max(A) 'Último pedido'\", 0)"
    );
    cl.getRange("A1:G1").setFontWeight("bold");
    cl.setFrozenRows(1);
  }

  // Config
  const co = hoja(T.config);
  if (co.getLastRow() < 1) {
    co.getRange(1, 1, 1, 3).setValues([["Clave","Valor","Para qué sirve"]]).setFontWeight("bold");
    co.getRange(2, 1, 8, 3).setValues([
      ["clave", generarClave(), "Clave del panel de la empresa y del cuadro de resultados. Cámbiala cuando quieras."],
      ["whatsapp", "", "Número de cierres en formato 58424XXXXXXX. Vacío = el cliente elige a quién enviar."],
      ["minimo_mayor", 100, "USD. Desde este monto el pedido pasa solo a Precio Mayor."],
      ["dia_cero", "2026-12-17", "Fecha desde la que se mide todo."],
      ["clientes_dia_cero", "", "Clientes activos el día cero (lo da la empresa)."],
      ["ventas_mes_dia_cero", "", "Ventas promedio al mes de los 3 meses antes del día cero, en USD (lo da la empresa)."],
      ["comision_pct", 0, "Porcentaje sobre lo cobrado. Con 0 no se muestra en el cuadro."],
      ["version", VERSION, "No tocar."]
    ]);
    co.getRange("B2:B9").setNumberFormat("@");
    co.autoResizeColumns(1, 3);
  }

  // Quita la hoja vacía que trae un archivo nuevo
  const vacia = ss.getSheetByName("Hoja 1") || ss.getSheetByName("Sheet1") || ss.getSheetByName("Hoja1");
  if (vacia && ss.getSheets().length > 1 && vacia.getLastRow() === 0) ss.deleteSheet(vacia);

  cargarPrueba_();
  Logger.log("Hoja lista. Ahora: Implementar > Nueva implementación > Aplicación web.");
}

function generarClave() {
  const a = "abcdefghjkmnpqrstuvwxyz23456789";
  let s = "clk-";
  for (let i = 0; i < 6; i++) s += a.charAt(Math.floor(Math.random() * a.length));
  return s;
}

/* ================= Web ================= */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.a === "catalogo") return json_(catalogo_());
    if (p.a === "cuadro") { exigirClave_(p.clave); return json_(cuadro_()); }
    if (p.a === "ping") return json_({ ok: true, version: VERSION });
    return json_({ ok: false, error: "Acción desconocida" });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (x) { return json_({ ok: false, error: "JSON inválido" }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    asegurar_();
    if (b.a === "pedido") return json_(guardarPedido_(b.pedido || {}));
    exigirClave_(b.clave);
    if (b.a === "login") return json_({ ok: true, usuario: QUIEN, rol: ROL });
    if (SOLO_ADMIN[b.a]) exigirAdmin_();
    if (b.a === "producto") { const r = guardarProducto_(b.producto || {}); if (r.ok) log_((b.producto || {}).sku || "", "Cambió un producto", "", resumen_(b.producto)); return json_(r); }
    if (b.a === "nuevo") { const r = nuevoProducto_(b.producto || {}); if (r.ok) log_((b.producto || {}).sku || (b.producto || {}).codigo || "", "Agregó un producto", "", resumen_(b.producto)); return json_(r); }
    if (b.a === "promo") { const r = nuevaPromo_(b.promo || {}); if (r.ok) log_("Promo", "Publicó una promoción", "", resumen_(b.promo)); return json_(r); }
    if (b.a === "estado") return json_(cambiarEstado_(b.id, b.estado, b.cobrado));
    if (b.a === "editar") return json_(editarPedido_(b.id, b.cambios || {}));
    if (b.a === "contacto") return json_(anotarContacto_(b.id, b.cliente));
    if (b.a === "vendedores") return json_(guardarVendedores_(b.lista || []));
    if (b.a === "seguidores") return json_(guardarSeguidores_(b.seguidores || {}));
    if (b.a === "limpiarPrueba") { const r = limpiarPrueba_(); log_("", "Borró los pedidos de prueba", "", r.borrados + " pedidos"); return json_(r); }
    return json_({ ok: false, error: "Acción desconocida" });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= Lectura ================= */

function filas_(nombre) {
  const sh = libro_().getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function config_() {
  const o = {};
  filas_(T.config).forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return o;
}

/** Quién está haciendo el cambio en esta llamada. Lo fija exigirClave_. */
let QUIEN = "", ROL = "";
const ADMIN = "Administrador", VEND = "Vendedor";
/** Acciones reservadas al Administrador. El Vendedor solo gestiona pedidos. */
const SOLO_ADMIN = { producto: 1, nuevo: 1, promo: 1, seguidores: 1, limpiarPrueba: 1, vendedores: 1 };
function exigirAdmin_() { if (ROL !== ADMIN) throw new Error("Tu usuario no tiene permiso para esto. Pídeselo a un administrador."); }

/** Cada persona entra con su propia clave (pestaña Usuarios). Devuelve su nombre. */
function exigirClave_(c) {
  c = String(c || "").trim();
  if (!c) throw new Error("Clave incorrecta");
  const us = filas_(T.usuarios).filter(r => String(r[0] || "").trim() && String(r[1] || "").trim());
  if (us.length) {
    const u = us.filter(r => String(r[1]).trim() === c)[0];
    if (!u) throw new Error("Clave incorrecta");
    if (/^no$/i.test(String(u[2] || "").trim())) throw new Error("Este acceso está desactivado");
    QUIEN = String(u[0]).trim();
    const conRol = String(libro_().getSheetByName(T.usuarios).getRange(1, 5).getValue()) === "Rol";   // hojas anteriores a los roles: todos administran
    ROL = !conRol || /^admin/i.test(String(u[4] || "").trim()) ? ADMIN : VEND;
    return QUIEN;
  }
  const k = String(config_().clave || "").trim();   // hojas anteriores a la pestaña Usuarios
  if (!k || c !== k) throw new Error("Clave incorrecta");
  QUIEN = "Administración"; ROL = ADMIN;
  return QUIEN;
}

/** Deja escrito en la pestaña Historial quién hizo qué. */
function log_(id, que, antes, despues) {
  const sh = libro_().getSheetByName(T.historial);
  if (!sh) return;
  const t = v => v instanceof Date ? Utilities.formatDate(v, "America/Caracas", "yyyy-MM-dd HH:mm") : String(v == null ? "" : v).slice(0, 200);
  sh.appendRow([new Date(), String(id || ""), QUIEN || "Sin identificar", que, t(antes), t(despues)]);
}
const resumen_ = o => { try { return Object.keys(o || {}).map(k => k + ": " + o[k]).join(" · ").slice(0, 200); } catch (x) { return ""; } };

const num_ = v => (v === "" || v === null || v === undefined || isNaN(Number(v))) ? null : Number(v);
const dia_ = (v, hora) => {
  if (v instanceof Date) return Utilities.formatDate(v, "America/Caracas", "yyyy-MM-dd") + hora;
  const t = String(v || "").trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(t) ? t + hora : t;
};
const fecha_ = v => v instanceof Date ? Utilities.formatDate(v, "America/Caracas", "yyyy-MM-dd'T'HH:mm:ss") + "-04:00" : String(v || "");

function catalogo_() {
  const productos = filas_(T.productos).filter(r => r[0] && r[13] !== false).map(r => ({
    sku: String(r[0]).trim(), n: String(r[1]), cat: String(r[2]), tipo: String(r[3]), ref: String(r[4]),
    m: num_(r[5]), g: num_(r[6]), d: num_(r[7]), stock: num_(r[8]),
    out: r[9] === true, nuevo: r[10] === true, f: String(r[11] || ""), foto: String(r[12] || "")
  })).filter(p => p.m !== null);
  const promos = filas_(T.promos).filter(r => r[0] && r[6] !== false).map(r => ({
    titulo: String(r[0]), texto: String(r[1] || ""),
    desde: dia_(r[2], "T00:00:00-04:00"), hasta: dia_(r[3], "T23:59:59-04:00"),
    skus: String(r[4] || "").split(/[,\s]+/).filter(Boolean), etiqueta: String(r[5] || "En promo")
  }));
  const c = config_();
  return { ok: true, productos, promos, config: { whatsapp: String(c.whatsapp || "").replace(/\D/g, ""), minimoMayor: num_(c.minimo_mayor) } };
}

function cuadro_() {
  const c = config_();
  const pedidos = filas_(T.pedidos).filter(r => r[1]).map(r => ({
    fecha: fecha_(r[0]), id: String(r[1]), vendedor: String(r[2] || ""), red: String(r[3] || ""), cerrado: String(r[4] || ""),
    lista: String(r[5] || ""), tienda: String(r[6] || ""), rif: String(r[7] || ""), ciudad: String(r[8] || ""),
    entrega: String(r[9] || ""), direccion: String(r[10] || ""), correo: String(r[11] || ""), telefono: String(r[19] || ""),
    notas: String(r[17] || ""), editado: r[20] ? fecha_(r[20]) : "", comPct: ROL === ADMIN ? num_(r[21]) : null,
    productos: String(r[12] || ""), unidades: num_(r[13]) || 0, total: num_(r[14]) || 0,
    estado: String(r[15] || "Pendiente"), cobrado: num_(r[16]), prueba: String(r[17] || "").indexOf("PRUEBA") === 0,
    detalle: (() => { try { return JSON.parse(r[18] || "[]"); } catch (x) { return []; } })()
  }));
  const hist = {};
  filas_(T.historial).forEach(r => { const id = String(r[1] || ""); if (!id) return; (hist[id] = hist[id] || []).push({ f: fecha_(r[0]), q: String(r[2] || ""), que: String(r[3] || ""), a: String(r[4] || ""), d: String(r[5] || "") }); });
  pedidos.forEach(p => { p.historial = hist[p.id] || []; });
  const seguidores = filas_(T.seguidores).filter(r => r[0]).map(r => ({ fecha: fecha_(r[0]), ig: num_(r[1]), tt: num_(r[2]), fb: num_(r[3]) }));
  return {
    ok: true, usuario: QUIEN, rol: ROL, pedidos, seguidores: ROL === ADMIN ? seguidores : [], vendedores: ROL === ADMIN ? vendedores_() : [],
    config: {
      dia_cero: c.dia_cero instanceof Date ? Utilities.formatDate(c.dia_cero, "America/Caracas", "yyyy-MM-dd") : String(c.dia_cero || ""),
      clientes_dia_cero: num_(c.clientes_dia_cero), ventas_mes_dia_cero: num_(c.ventas_mes_dia_cero), comision_pct: num_(c.comision_pct) || 0
    }
  };
}

/* ================= Escritura ================= */

function guardarPedido_(p) {
  const id = String(p.id || "").replace(/[^A-Z0-9-]/gi, "").slice(0, 24);
  if (!id) return { ok: false, error: "Pedido sin número" };
  const sh = libro_().getSheetByName(T.pedidos);
  // No duplicar si el cliente pulsa dos veces
  const ult = sh.getLastRow();
  if (ult > 1) {
    const ids = sh.getRange(Math.max(2, ult - 200), 2, Math.min(200, ult - 1), 1).getValues().map(r => r[0]);
    if (ids.indexOf(id) >= 0) return { ok: true, repetido: true };
  }
  const items = (p.items || []).slice(0, 200).map(i => ({ sku: String(i.sku).slice(0, 30), n: String(i.n).slice(0, 40), q: Math.max(0, Math.round(Number(i.q) || 0)), precio: Number(i.precio) || 0 }));
  const unidades = items.reduce((s, i) => s + i.q, 0);
  const total = Math.round(items.reduce((s, i) => s + i.q * i.precio, 0) * 100) / 100;
  const txt = v => String(v || "").slice(0, 120);
  sh.appendRow([
    new Date(), id, txt(p.vendedor), txt(p.red) || "Web", txt(p.cerrado), txt(p.lista), txt(p.tienda), txt(p.rif).toUpperCase(), txt(p.ciudad),
    txt(p.entrega), txt(p.direccion), txt(p.correo), items.map(i => i.q + " x " + i.n).join(" · "), unidades, total,
    "Pendiente", "", "", JSON.stringify(items), txt(p.telefono).replace(/[^\d+ ()-]/g, "").slice(0, 24), ""
  ]);
  return { ok: true, id };
}

/**
 * Suma o resta del almacén las unidades de un pedido. Solo toca productos que tienen existencia anotada.
 * Los pedidos de prueba (notas que empiezan por PRUEBA) nunca mueven inventario.
 */
function moverInventario_(shPed, fila, id, signo) {
  if (String(shPed.getRange(fila, 18).getValue()).indexOf("PRUEBA") === 0) return [];
  let items = [];
  try { items = JSON.parse(shPed.getRange(fila, 19).getValue() || "[]"); } catch (x) { return []; }
  const pr = libro_().getSheetByName(T.productos), out = [];
  items.forEach(it => {
    const q = Math.max(0, Math.round(Number(it.q) || 0)), r = filaPorSku_(pr, String(it.sku || "").trim());
    if (!r || !q) return;
    const c = pr.getRange(r, 9), act = c.getValue();
    if (act === "" || act === null || isNaN(Number(act))) return;   // sin existencia anotada: no se lleva inventario de ese producto
    const nuevo = Number(act) + signo * q;   // puede quedar en negativo: avisa de que se vendió más de lo que había, y al deshacer vuelve exacto
    c.setValue(nuevo);
    out.push({ n: String(it.n || it.sku), de: Number(act), a: nuevo });
  });
  if (out.length) log_(id, signo < 0 ? "Salió del almacén" : "Volvió al almacén", out.map(o => o.n + " " + o.de).join(" · "), out.map(o => o.n + " " + o.a).join(" · "));
  return out;
}

/** Deja anotado en el historial que alguien escribió a un cliente para que vuelva a comprar. */
function anotarContacto_(id, cliente) {
  const sh = libro_().getSheetByName(T.pedidos);
  const v = sh.getRange(2, 2, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(id)) {
    log_(id, "Contactó al cliente por WhatsApp", "", String(cliente || "").slice(0, 80));
    return { ok: true };
  }
  return { ok: false, error: "Pedido no encontrado" };
}

function filaPorSku_(sh, sku) {
  const v = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() === sku) return i + 2;
  return 0;
}

function guardarProducto_(p) {
  const sh = libro_().getSheetByName(T.productos);
  const r = filaPorSku_(sh, String(p.sku || ""));
  if (!r) return { ok: false, error: "No encuentro ese producto en la hoja" };
  sh.getRange(r, 6, 1, 6).setValues([[p.m, p.g, p.d === null || p.d === undefined ? "" : p.d, p.stock === null || p.stock === undefined ? "" : p.stock, !!p.out, !!p.nuevo]]);
  return { ok: true };
}

function nuevoProducto_(p) {
  const sh = libro_().getSheetByName(T.productos);
  const sku = String(p.sku || "").trim();
  if (!sku || filaPorSku_(sh, sku)) return { ok: false, error: "Ese código ya está en el catálogo" };
  sh.appendRow([sku, p.n, p.cat, p.tipo, "", p.m, p.g, "", p.stock === null ? "" : p.stock, false, true, p.f || "", "", true]);
  const r = sh.getLastRow();
  sh.getRange(r, 10, 1, 2).insertCheckboxes().setValues([[false, true]]);
  sh.getRange(r, 14).insertCheckboxes().check();
  return { ok: true };
}

function nuevaPromo_(p) {
  const sh = libro_().getSheetByName(T.promos);
  const hoy = Utilities.formatDate(new Date(), "America/Caracas", "yyyy-MM-dd");
  // Una sola promo activa a la vez desde el panel: apaga las anteriores
  if (sh.getLastRow() > 1) sh.getRange(2, 7, sh.getLastRow() - 1, 1).uncheck();
  sh.appendRow([p.titulo, p.texto || "", hoy, p.hasta, (p.skus || []).join(", "), p.etiqueta || "En promo", true]);
  sh.getRange(sh.getLastRow(), 7).insertCheckboxes().check();
  return { ok: true };
}

function cambiarEstado_(id, estado, cobrado) {
  if (ESTADOS.indexOf(estado) < 0) return { ok: false, error: "Estado no válido" };
  const sh = libro_().getSheetByName(T.pedidos);
  const v = sh.getRange(2, 2, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(id)) {
    const total = sh.getRange(i + 2, 15).getValue();
    const monto = estado === "Cobrado" ? (num_(cobrado) !== null ? num_(cobrado) : total) : "";
    const antes = String(sh.getRange(i + 2, 16).getValue() || "Pendiente");
    sh.getRange(i + 2, 16, 1, 2).setValues([[estado, monto]]);
    // Comisión del vendedor: se congela con el porcentaje vigente al cobrar, así un cambio posterior no altera lo ya ganado
    if (antes !== "Cobrado" && estado === "Cobrado") { const vend = String(sh.getRange(i + 2, 3).getValue() || "").trim(); sh.getRange(i + 2, 22).setValue(vend ? pctDe_(vend) : ""); }
    else if (antes === "Cobrado" && estado !== "Cobrado") sh.getRange(i + 2, 22).setValue("");
    if (antes !== estado) log_(id, "Cambió el estado", antes, estado + (estado === "Cobrado" ? " · $" + Number(monto).toFixed(2).replace(".", ",") : ""));
    // Inventario: al cobrar salen las unidades del almacén; si se deshace el cobro, vuelven
    let inventario = [];
    if (antes !== "Cobrado" && estado === "Cobrado") inventario = moverInventario_(sh, i + 2, id, -1);
    else if (antes === "Cobrado" && estado !== "Cobrado") inventario = moverInventario_(sh, i + 2, id, 1);
    return { ok: true, inventario };
  }
  return { ok: false, error: "No encuentro ese pedido" };
}

/** Columnas que se pueden corregir desde la ficha del pedido (número de columna en la pestaña Pedidos). */
const EDITABLES = { vendedor: 3, cerrado: 5, tienda: 7, rif: 8, ciudad: 9, entrega: 10, direccion: 11, correo: 12, cobrado: 17, notas: 18, telefono: 20 };

const ETIQUETAS = { vendedor: "el vendedor", cerrado: "dónde se cerró", tienda: "la tienda o nombre", rif: "el RIF o cédula", ciudad: "la ciudad", entrega: "la forma de entrega", direccion: "la dirección", correo: "el correo", cobrado: "el monto cobrado", notas: "las notas", telefono: "el teléfono" };

function editarPedido_(id, cambios) {
  const sh = libro_().getSheetByName(T.pedidos);
  const v = sh.getRange(2, 2, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(id)) {
    const fila = i + 2; let n = 0;
    Object.keys(cambios).forEach(k => {
      const col = EDITABLES[k]; if (!col) return;
      if (k === "vendedor" && ROL !== ADMIN) return;   // a quién se le anota la venta solo lo cambia un administrador
      let val = String(cambios[k] == null ? "" : cambios[k]).trim().slice(0, 160);
      if (k === "cobrado") { if (sh.getRange(fila, 16).getValue() !== "Cobrado") return; val = num_(val.replace(",", ".")); if (val === null || val < 0) return; }
      if (k === "vendedor") val = val.toUpperCase().replace(/[^A-Z0-9-]/g, "").slice(0, 20);
      if (k === "rif") val = val.toUpperCase();
      if (k === "telefono") val = val.replace(/[^\d+ ()-]/g, "").slice(0, 24);
      const antes = sh.getRange(fila, col).getValue();
      if (String(antes == null ? "" : antes) === String(val)) return;
      sh.getRange(fila, col).setValue(val); n++;
      if (k === "vendedor" && sh.getRange(fila, 16).getValue() === "Cobrado") sh.getRange(fila, 22).setValue(val ? pctDe_(val) : "");
      log_(id, "Corrigió " + (ETIQUETAS[k] || k), antes, val);
    });
    if (n) sh.getRange(fila, 21).setValue(new Date());
    return { ok: true, cambios: n };
  }
  return { ok: false, error: "No encuentro ese pedido" };
}

/** Pone las columnas nuevas en hojas creadas con una versión anterior. */
function asegurar_() {
  asegurarControl_();
  asegurarComision_();
  const sh = libro_().getSheetByName(T.pedidos);
  if (!sh || sh.getRange(1, 20).getValue() === "Teléfono") return;
  if (sh.getMaxColumns() < 21) sh.insertColumnsAfter(sh.getMaxColumns(), 21 - sh.getMaxColumns());
  sh.getRange(1, 20, 1, 2).setValues([["Teléfono", "Última edición"]]).setFontWeight("bold").setBackground("#111418").setFontColor("#ffffff");
  sh.getRange(2, 20, sh.getMaxRows() - 1, 1).setNumberFormat("@");
  sh.getRange(2, 21, sh.getMaxRows() - 1, 1).setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat("yyyy-mm-dd hh:mm");
}

/** Pestaña Vendedores (porcentaje de cada uno) y columna Comisión % en Pedidos. */
function asegurarComision_() {
  const ss = libro_();
  if (!ss.getSheetByName(T.vendedores)) {
    const v = ss.insertSheet(T.vendedores);
    v.getRange(1, 1, 1, 3).setValues([["Vendedor", "Comisión %", "Notas"]]).setFontWeight("bold").setBackground("#111418").setFontColor("#ffffff");
    v.setFrozenRows(1); v.getRange("A2:A").setNumberFormat("@"); v.getRange("B2:B").setNumberFormat("0.##");
    v.getRange(1, 5).setValue("El porcentaje se cambia desde el panel (pestaña Vendedores). Es lo que la empresa le paga a cada vendedor sobre lo cobrado.");
  }
  const sh = ss.getSheetByName(T.pedidos);
  if (sh && sh.getRange(1, 22).getValue() !== "Comisión %") {
    if (sh.getMaxColumns() < 22) sh.insertColumnsAfter(sh.getMaxColumns(), 22 - sh.getMaxColumns());
    sh.getRange(1, 22).setValue("Comisión %").setFontWeight("bold").setBackground("#111418").setFontColor("#ffffff");
    sh.getRange(2, 22, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat("0.##");
  }
}

/** Lista de vendedores con su porcentaje. */
function vendedores_() {
  return filas_(T.vendedores).filter(r => String(r[0] || "").trim()).map(r => ({ v: String(r[0]).trim().toUpperCase(), pct: num_(r[1]) || 0 }));
}
function pctDe_(vend) {
  const c = String(vend || "").trim().toUpperCase(), x = vendedores_().filter(r => r.v === c)[0];
  return x ? x.pct : 0;
}

/** Guarda los porcentajes. Antes de cambiar uno, congela el porcentaje anterior en los cobros que aún no lo tenían. */
function guardarVendedores_(lista) {
  const ss = libro_(), sh = ss.getSheetByName(T.vendedores), ped = ss.getSheetByName(T.pedidos);
  const antes = {}; vendedores_().forEach(r => { antes[r.v] = r.pct; });
  const nuevo = [], vistos = {};
  (lista || []).slice(0, 100).forEach(x => {
    const v = String(x.v || "").toUpperCase().replace(/[^A-Z0-9-]/g, "").slice(0, 20), p = num_(String(x.pct == null ? "" : x.pct).replace(",", "."));
    if (!v || vistos[v] || p === null || p < 0 || p > 100) return;
    vistos[v] = 1; nuevo.push([v, Math.round(p * 100) / 100, ""]);
  });
  const notas = {}; filas_(T.vendedores).forEach(r => { notas[String(r[0]).trim().toUpperCase()] = r[2]; });
  if (ped && ped.getLastRow() > 1) {
    const d = ped.getRange(2, 1, ped.getLastRow() - 1, 22).getValues();
    nuevo.forEach(n => {
      if (antes[n[0]] === undefined || !(antes[n[0]] > 0) || antes[n[0]] === n[1]) return;
      d.forEach((r, i) => { if (String(r[2]).toUpperCase() === n[0] && r[15] === "Cobrado" && (r[21] === "" || r[21] == null)) ped.getRange(i + 2, 22).setValue(antes[n[0]]); });
    });
  }
  nuevo.forEach(n => { n[2] = notas[n[0]] || ""; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
  if (nuevo.length) { sh.getRange(2, 1, nuevo.length, 3).setValues(nuevo); sh.getRange(2, 1, nuevo.length, 1).setNumberFormat("@"); }
  nuevo.forEach(n => { if ((antes[n[0]] || 0) !== n[1]) log_(n[0], "Cambió la comisión del vendedor", (antes[n[0]] || 0) + "%", n[1] + "%"); });
  return { ok: true, vendedores: vendedores_() };
}

/** Crea las pestañas Usuarios e Historial si faltan. El primer usuario hereda la clave que ya existía. */
function asegurarControl_() {
  const ss = libro_();
  const cab = (sh, cols) => { sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold").setBackground("#111418").setFontColor("#ffffff"); sh.setFrozenRows(1); };
  if (!ss.getSheetByName(T.usuarios)) {
    const u = ss.insertSheet(T.usuarios);
    cab(u, ["Nombre", "Clave", "Activo", "Notas", "Rol"]);
    u.getRange("B2:B").setNumberFormat("@");
    const vieja = String(config_().clave || "").trim() || generarClave();
    u.getRange(2, 1, 2, 5).setValues([
      ["Yoel", vieja, "Sí", "Una fila por persona. Cada quien entra con su clave y sus cambios quedan a su nombre.", ADMIN],
      ["Adriana", generarClave(), "Sí", "Para quitar el acceso a alguien, escribe No en Activo. Para darlo, agrega una fila con nombre y clave.", ADMIN]
    ]);
    u.setColumnWidth(4, 620);
  }
  // Roles: quien ya estaba queda como Administrador; una fila nueva sin rol entra como Vendedor
  const us = ss.getSheetByName(T.usuarios);
  if (String(us.getRange(1, 5).getValue()) !== "Rol") {
    us.getRange(1, 5).setValue("Rol").setFontWeight("bold").setBackground("#111418").setFontColor("#ffffff");
    const n = us.getLastRow() - 1;
    if (n > 0) us.getRange(2, 5, n, 1).setValues(us.getRange(2, 1, n, 1).getValues().map(r => [r[0] ? ADMIN : ""]));
    us.getRange(2, 5, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([ADMIN, VEND], true).build());
    us.getRange(us.getLastRow() + 2, 4).setValue("Rol Administrador: todo. Rol Vendedor: solo ve y gestiona pedidos; no cambia precios, promos ni ve el cuadro. Sin rol = Vendedor.");
  }
  if (!ss.getSheetByName(T.historial)) {
    const h = ss.insertSheet(T.historial);
    cab(h, ["Fecha", "N.º pedido", "Quién", "Qué hizo", "Antes", "Después"]);
    h.getRange("A2:A").setNumberFormat("yyyy-mm-dd hh:mm");
    h.getRange("E2:F").setNumberFormat("@");
  }
}

function guardarSeguidores_(s) {
  const sh = libro_().getSheetByName(T.seguidores);
  sh.appendRow([new Date(), num_(s.ig) === null ? "" : num_(s.ig), num_(s.tt) === null ? "" : num_(s.tt), num_(s.fb) === null ? "" : num_(s.fb), String(s.nota || "").slice(0, 120)]);
  return { ok: true };
}

function limpiarPrueba_() {
  const sh = libro_().getSheetByName(T.pedidos);
  let n = 0;
  for (let r = sh.getLastRow(); r >= 2; r--) {
    if (String(sh.getRange(r, 18).getValue()).indexOf("PRUEBA") === 0) { sh.deleteRow(r); n++; }
  }
  return { ok: true, borrados: n };
}

/* ================= Datos iniciales ================= */

const PRODUCTOS_INICIALES = [
  ["ckm-02","CKM-02","Audio","Manos libres","170002",1.60,1.40,"","",false,false,"Jack 3.5 mm · cable 100 cm · varios colores","",true],
  ["hfb-02","HFB-02","Audio","Audífonos Bluetooth","13307",9.00,8.50,"","",false,false,"Bluetooth 5.3 · carga tipo C · 3 a 5 horas de uso","",true],
  ["s10-v8","S10 V8","Cargadores","Cargador con cable","150031",1.60,1.30,"","",false,false,"3.1 A · cable V8 de 100 cm · blanco","",true],
  ["qg-02","QG-02","Cargadores","Taco 45W","",4.50,4.00,"","",false,false,"PD Fast 45 W · cable de nailon 100 cm","",true],
  ["qc-01","QC-01","Cargadores","Cargador 3 AMP","10254",4.50,3.50,"","",false,false,"Quick Charge 3.0 · V8 · corta la energía al completar la carga","",true],
  ["qc-06","QC-06","Cargadores","Cargador 67W","150025",6.00,5.00,"","",false,false,"67 W · tipo C a C · cable 100 cm","",true],
  ["qc-08","QC-08","Cargadores","Cargador 180W","",8.00,6.00,"","",false,false,"180 W · 3 puertos · tipo C a C","",true],
  ["ms02-v8","MS02 V8","Cables","Cable inteligente","",3.50,3.00,"","",false,false,"Nailon 1 m · luz LED · chip inteligente","",true],
  ["ms02-tc","MS02 TC a TC","Cables","Cable inteligente","",3.50,3.00,"","",false,false,"Nailon 1 m · luz LED · tipo C a C","",true],
  ["ts1-tc","TS1 TC-TC","Cables","Carga rápida 5A","140013",2.50,2.00,"","",false,false,"Nailon 1 m · 5 A · tipo C a C","",true],
  ["ts1-iph","TS1 TC-IPH","Cables","Carga rápida 5A","140037",2.50,2.20,"","",false,false,"Nailon 1 m · 5 A · tipo C a iPhone","",true],
  ["ts1-v8","TS1 V8","Cables","Carga rápida 5A","140036",2.50,2.20,"","",false,false,"Nailon 1 m · 5 A · USB a V8","",true],
  ["tpu03-v8","TPU-03 Tipo C / V8","Cables","Cable 3.4A","140031 / 140030",1.40,1.20,"","",false,false,"Nailon 1 m · 3.4 A · carga y datos","",true],
  ["tpu03-tc","TPU-03 TC/TC","Cables","Cable 3.4A","140028",1.40,1.20,"","",false,false,"Nailon 1 m · 3.4 A · tipo C a C","",true],
  ["tpu03-iph","TPU-03 TC/IPH","Cables","Cable 3.4A","140029",1.40,1.20,"","",false,false,"Nailon 1 m · 3.4 A · tipo C a iPhone","",true],
  ["tpu02-cc","TPU-02 C/C","Cables","Cable 2.4A","",1.20,1.00,"","",false,false,"1 m · 2.4 A · tipo C a C","",true]
];

/** Pedidos de prueba para ver el cuadro funcionando. Se borran desde el panel ("Borrar pedidos de prueba"). */
function cargarPrueba_() {
  const sh = libro_().getSheetByName(T.pedidos);
  if (sh.getLastRow() > 1) return;
  const ven = ["", "", "", "JOSE", "MARIA", "LUIS"], red = ["Instagram", "TikTok", "Web", "WhatsApp", "Facebook"];
  const tiendas = [["Accesorios El Rápido","J-40123456-1","Caracas"],["Cel Shop Petare","V-18234567","Caracas"],["Tecno Valencia","J-41234567-2","Valencia"],["Mundo Móvil","J-29876543-0","Maracay"],["La Esquina del Cable","V-20345678","Barquisimeto"],["Full Cargas","J-50112233-4","Caracas"],["Celulares Paola","V-22456789","Los Teques"],["Punto Digital","J-40998877-6","Puerto La Cruz"]];
  const prods = PRODUCTOS_INICIALES;
  let semilla = 7; const rnd = () => (semilla = semilla * 16807 % 2147483647) / 2147483647;
  const filas = [], hoy = new Date();
  for (let k = 0; k < 28; k++) {
    const f = new Date(hoy.getTime() - Math.floor(rnd() * 28) * 864e5 - Math.floor(rnd() * 9) * 36e5);
    const t = tiendas[Math.floor(rnd() * tiendas.length)], v = ven[Math.floor(rnd() * ven.length)];
    const items = [];
    for (let j = 0, n = 1 + Math.floor(rnd() * 4); j < n; j++) { const p = prods[Math.floor(rnd() * prods.length)]; items.push({ sku: p[0], n: p[1], q: 12 * (1 + Math.floor(rnd() * 4)), precio: p[5] }); }
    const total = Math.round(items.reduce((s, i) => s + i.q * i.precio, 0) * 100) / 100;
    const est = k < 4 ? "Pendiente" : (rnd() < 0.82 ? "Cobrado" : "No concretado");
    filas.push([f, "CLK-P" + (1000 + k), v, v ? (rnd() < 0.5 ? "WhatsApp" : "Instagram") : red[Math.floor(rnd() * red.length)], v && rnd() < 0.4 ? "Mostrador" : "", total >= 100 ? "Precio Mayor" : "Detal",
      t[0], t[1], t[2], "Envío por encomienda", "", "", items.map(i => i.q + " x " + i.n).join(" · "), items.reduce((s, i) => s + i.q, 0), total,
      est, est === "Cobrado" ? total : "", "PRUEBA", JSON.stringify(items), "", ""]);
  }
  filas.sort((a, b) => a[0] - b[0]);
  sh.getRange(2, 1, filas.length, filas[0].length).setValues(filas);
}
