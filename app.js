/* Caja Frutería Cauca — punto de venta sencillo, funciona sin internet */
'use strict';
const VERSION = '1.1.1';
const UNIDADES = ['pieza', 'kg', 'manojo', 'paquete'];
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
const money = n => '$' + r2(n).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const hoyStr = (d = new Date()) => d.toLocaleDateString('en-CA'); // AAAA-MM-DD local
const norm = s => String(s ?? '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();

/* ---------------- Almacenamiento ---------------- */
const LS = {
  get(k, def) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : def; } catch { return def; } },
  set(k, v) { localStorage.setItem(k, JSON.stringify(v)); }
};
let catalogo = LS.get('pos_catalogo', null);
if (!catalogo) { catalogo = JSON.parse(JSON.stringify(window.CATALOGO_INICIAL)); LS.set('pos_catalogo', catalogo); }
const AJ_DEF = { tc: '', app1: 'Tarjeta App 1', app2: 'Tarjeta App 2', nombre: 'Frutería Cauca', pie: '¡Gracias por su compra!' };
let ajustes = Object.assign({}, AJ_DEF, LS.get('pos_ajustes', {}));
const guardarCatalogo = () => LS.set('pos_catalogo', catalogo);

// Ventas en IndexedDB (aguanta muchos meses de ventas)
let ventas = [];
const DB = {
  db: null,
  open() {
    return new Promise((res, rej) => {
      const rq = indexedDB.open('caja_cauca', 1);
      rq.onupgradeneeded = () => rq.result.createObjectStore('ventas', { keyPath: 'folio' });
      rq.onsuccess = () => { this.db = rq.result; res(); };
      rq.onerror = () => rej(rq.error);
    });
  },
  all() {
    return new Promise((res, rej) => {
      const rq = this.db.transaction('ventas').objectStore('ventas').getAll();
      rq.onsuccess = () => res(rq.result); rq.onerror = () => rej(rq.error);
    });
  },
  put(v) {
    return new Promise((res, rej) => {
      const tx = this.db.transaction('ventas', 'readwrite');
      tx.objectStore('ventas').put(v); tx.oncomplete = res; tx.onerror = () => rej(tx.error);
    });
  },
  clear() {
    return new Promise((res, rej) => {
      const tx = this.db.transaction('ventas', 'readwrite');
      tx.objectStore('ventas').clear(); tx.oncomplete = res; tx.onerror = () => rej(tx.error);
    });
  }
};
function siguienteFolio() {
  const max = ventas.reduce((m, v) => Math.max(m, v.folio), 0);
  const f = Math.max(max, LS.get('pos_folio', 0)) + 1;
  LS.set('pos_folio', f); return f;
}

/* ---------------- Utilidades UI ---------------- */
function toast(msg, ms = 2200) {
  const t = $('#toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add('hidden'), ms);
}
function abrirModal(html) { $('#modalBox').innerHTML = html; $('#modal').classList.remove('hidden'); }
function cerrarModal() { $('#modal').classList.add('hidden'); $('#modalBox').innerHTML = ''; }
$('#modal').addEventListener('click', e => { if (e.target.id === 'modal') cerrarModal(); });
function confirmar(msg, onSi, txtSi = 'Sí') {
  abrirModal(`<h2>${esc(msg)}</h2><div class="acciones-modal"><button class="btn sec" id="cNo">No</button><button class="btn danger" id="cSi">${esc(txtSi)}</button></div>`);
  $('#cNo').onclick = cerrarModal; $('#cSi').onclick = () => { cerrarModal(); onSi(); };
}
const nombreMetodo = m => ({ efectivo: 'Efectivo', dolares: 'Dólares', transferencia: 'Transferencia', app1: ajustes.app1, app2: ajustes.app2 }[m] || m);
const categorias = () => [...new Set(catalogo.map(p => p.categoria))];
const unidadTxt = u => ({ kg: 'kg', pieza: 'pza', manojo: 'manojo', paquete: 'paq' }[u] || u);

async function guardarArchivo(wb, nombre) {
  const data = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const tactil = 'ontouchstart' in window || navigator.maxTouchPoints > 0;
  try {
    const file = new File([blob], nombre, { type: blob.type });
    if (tactil && navigator.canShare && navigator.canShare({ files: [file] })) {
      await navigator.share({ files: [file], title: nombre });
      return;
    }
  } catch (e) { if (e && e.name === 'AbortError') return; }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = nombre;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

/* ---------------- Pestañas ---------------- */
let adminOk = false;
function mostrarTab(tab) {
  document.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('active', x.dataset.tab === tab));
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t.id === 'tab-' + tab));
  if (tab === 'vender') adminOk = false; // al regresar a vender se vuelve a bloquear
  if (tab === 'ventas') renderVentas();
  if (tab === 'catalogo') renderCatalogo();
  if (tab === 'ajustes') renderAjustes();
}
document.querySelectorAll('.tabs button').forEach(b => b.onclick = () => {
  const tab = b.dataset.tab;
  const protegida = window.ADMIN_HASH && (window.PROTEGIDAS || []).includes(tab);
  if (protegida && !adminOk) return pedirClave(() => { adminOk = true; mostrarTab(tab); });
  mostrarTab(tab);
});

/* ================= VENDER ================= */
let catActiva = 'Todos';
let carrito = []; // {pid,nombre,categoria,unidad,cantidad,precio,importe,porImporte}

function renderCats() {
  const cs = ['Todos', ...categorias()];
  if (!cs.includes(catActiva)) catActiva = 'Todos';
  $('#cats').innerHTML = cs.map(c => `<button class="${c === catActiva ? 'active' : ''}" data-c="${esc(c)}">${esc(c)}</button>`).join('');
}
$('#cats').onclick = e => { const b = e.target.closest('button'); if (!b) return; catActiva = b.dataset.c; renderCats(); renderGrid(); };

function renderGrid() {
  const q = norm($('#buscar').value);
  let lista = catalogo;
  if (q) lista = lista.filter(p => q.split(/\s+/).every(w => norm(p.nombre).includes(w) || norm(p.categoria).includes(w)));
  else if (catActiva !== 'Todos') lista = lista.filter(p => p.categoria === catActiva);
  $('#grid').innerHTML = lista.length ? lista.map(p => `
    <button class="prod ${p.unidad === 'kg' ? 'kg' : ''}" data-id="${esc(p.id)}">
      <span class="n">${esc(p.nombre)}</span>
      <span class="p">${money(p.precio)}/${unidadTxt(p.unidad)}</span>
    </button>`).join('') : `<div class="vacio">No encontré ese producto.<br><br><button class="btn sec" onclick="productoLibre()">➕ Venderlo como producto no listado</button></div>`;
}
$('#buscar').addEventListener('input', renderGrid);
$('#grid').onclick = e => {
  const b = e.target.closest('.prod'); if (!b) return;
  const p = catalogo.find(x => x.id === b.dataset.id); if (!p) return;
  if (p.unidad === 'kg') pedirImporte(p); else agregar(p, 1);
};

function agregar(p, cant) {
  const l = carrito.find(x => x.pid === p.id && !x.porImporte && x.precio === p.precio);
  if (l) { l.cantidad += cant; l.importe = r2(l.cantidad * l.precio); }
  else carrito.push({ pid: p.id, nombre: p.nombre, categoria: p.categoria, unidad: p.unidad, cantidad: cant, precio: p.precio, importe: r2(cant * p.precio), porImporte: false });
  renderCarrito();
  if ($('#buscar').value) { $('#buscar').value = ''; renderGrid(); }
  toast('✔ ' + p.nombre, 900);
}

// Teclado numérico reutilizable
function teclado(idMonto, getVal, setVal) {
  return {
    html: `<div class="teclado">${['1', '2', '3', '4', '5', '6', '7', '8', '9', '.', '0', '⌫'].map(k => `<button data-k="${k}">${k}</button>`).join('')}</div>`,
    bind() {
      $('#modalBox .teclado').onclick = e => {
        const k = e.target.dataset.k; if (!k) return;
        let v = getVal();
        if (k === '⌫') v = v.slice(0, -1);
        else if (k === '.') { if (!v.includes('.')) v = (v || '0') + '.'; }
        else { if (/\.\d\d$/.test(v)) return; v = (v === '0' ? '' : v) + k; }
        setVal(v);
      };
    }
  };
}

function pedirImporte(p, lineaExistente) {
  let val = lineaExistente ? String(lineaExistente.importe) : '';
  const t = teclado('#mMonto', () => val, v => { val = v; pintar(); });
  abrirModal(`<h2>${esc(p.nombre)}</h2>
    <div class="sub">${money(p.precio)} el kilo · escribe cuánto en <b>pesos</b></div>
    <div class="monto" id="mMonto"></div>
    <div class="sub" id="mKg" style="text-align:center"></div>
    <div class="rapidos">${[10, 15, 20, 25, 30, 40, 50, 100].map(n => `<button data-r="${n}">$${n}</button>`).join('')}</div>
    ${t.html}
    <div class="acciones-modal"><button class="btn sec" id="mCancel">Cancelar</button><button class="btn ok" id="mOk">Agregar</button></div>`);
  function pintar() {
    $('#mMonto').textContent = val ? '$' + val : '$0';
    const n = parseFloat(val) || 0;
    $('#mKg').textContent = n > 0 && p.precio > 0 ? `≈ ${(n / p.precio).toFixed(3)} kg` : '';
  }
  pintar(); t.bind();
  $('#modalBox .rapidos').onclick = e => { const r = e.target.dataset.r; if (r) { val = r; pintar(); } };
  $('#mCancel').onclick = cerrarModal;
  $('#mOk').onclick = () => {
    const n = r2(parseFloat(val));
    if (!(n > 0)) return toast('Escribe el importe en pesos');
    if (lineaExistente) { lineaExistente.importe = n; lineaExistente.cantidad = p.precio ? n / p.precio : 0; }
    else carrito.push({ pid: p.id, nombre: p.nombre, categoria: p.categoria, unidad: 'kg', cantidad: p.precio ? n / p.precio : 0, precio: p.precio, importe: n, porImporte: true });
    cerrarModal(); renderCarrito();
    if ($('#buscar').value) { $('#buscar').value = ''; renderGrid(); }
  };
}

function totalCarrito() { return r2(carrito.reduce((s, l) => s + l.importe, 0)); }
function renderCarrito() {
  const L = $('#lineas');
  if (!carrito.length) L.innerHTML = '<div class="vacio">Toca un producto para agregarlo</div>';
  else L.innerHTML = carrito.map((l, i) => `
    <div class="linea">
      <div class="ln" data-edit="${i}">${esc(l.nombre)}</div>
      <div class="li">${money(l.importe)}</div>
      <div class="ld" data-edit="${i}">${l.porImporte ? `≈ ${l.cantidad.toFixed(3)} kg a ${money(l.precio)}/kg` : `${l.cantidad} × ${money(l.precio)}`} ✏️</div>
      <div class="lc">
        ${l.porImporte ? '' : `<button data-menos="${i}">−</button><button data-mas="${i}">+</button>`}
        <button data-quitar="${i}">🗑</button>
      </div>
    </div>`).join('');
  const t = totalCarrito(), n = carrito.reduce((s, l) => s + (l.porImporte ? 1 : l.cantidad), 0);
  $('#total').textContent = money(t); $('#totalMovil').textContent = money(t); $('#nArt').textContent = n;
  $('#btnCobrar').disabled = $('#btnCobrarMovil').disabled = !carrito.length;
}
$('#lineas').onclick = e => {
  const d = e.target.dataset;
  if (d.mas !== undefined) { const l = carrito[d.mas]; l.cantidad++; l.importe = r2(l.cantidad * l.precio); }
  else if (d.menos !== undefined) { const l = carrito[d.menos]; l.cantidad--; if (l.cantidad <= 0) carrito.splice(d.menos, 1); else l.importe = r2(l.cantidad * l.precio); }
  else if (d.quitar !== undefined) carrito.splice(d.quitar, 1);
  else { const ed = e.target.closest('[data-edit]'); if (ed) return editarLinea(+ed.dataset.edit); return; }
  renderCarrito();
};
function editarLinea(i) {
  const l = carrito[i];
  if (l.porImporte) return pedirImporte({ id: l.pid, nombre: l.nombre, precio: l.precio }, l);
  abrirModal(`<h2>${esc(l.nombre)}</h2>
    <label>Cantidad</label><input type="number" id="eCant" inputmode="decimal" min="0" step="1" value="${l.cantidad}">
    <label>Precio para esta venta</label><input type="number" id="ePrecio" inputmode="decimal" min="0" step="0.5" value="${l.precio}">
    <p class="ayuda">Esto cambia el precio solo en esta venta. Para cambiarlo siempre, hazlo en Catálogo.</p>
    <div class="acciones-modal"><button class="btn sec" id="eCancel">Cancelar</button><button class="btn ok" id="eOk">Guardar</button></div>`);
  $('#eCancel').onclick = cerrarModal;
  $('#eOk').onclick = () => {
    const c = parseFloat($('#eCant').value), p = parseFloat($('#ePrecio').value);
    if (!(c > 0) || !(p >= 0)) return toast('Revisa cantidad y precio');
    l.cantidad = c; l.precio = r2(p); l.importe = r2(c * p); cerrarModal(); renderCarrito();
  };
}
$('#btnVaciar').onclick = () => { if (carrito.length) confirmar('¿Vaciar la venta actual?', () => { carrito = []; renderCarrito(); }, 'Vaciar'); };
$('#btnVerCarrito').onclick = () => $('#carrito').classList.add('abierto');
(() => { // botón cerrar del carrito en celular
  const b = document.createElement('button'); b.className = 'btn sec cerrar'; b.textContent = '← Productos';
  b.onclick = () => $('#carrito').classList.remove('abierto');
  $('.carrito-head').prepend(b);
})();

window.productoLibre = function productoLibre() {
  const q = $('#buscar').value;
  abrirModal(`<h2>Producto que no está en la lista</h2>
    <label>Nombre</label><input type="text" id="lNom" value="${esc(q)}" placeholder="Ej. Cilantro">
    <label>Precio</label><input type="number" id="lPre" inputmode="decimal" min="0" step="0.5">
    <label>Cantidad</label><input type="number" id="lCant" inputmode="decimal" min="1" step="1" value="1">
    <label style="display:flex;gap:8px;align-items:center;font-weight:600"><input type="checkbox" id="lGuardar" style="width:auto"> Guardarlo también en el catálogo (pide clave)</label>
    <div id="lExtra" style="display:none">
      <label>Categoría</label><input type="text" id="lCat" list="dlCats" value="Otros">
      <datalist id="dlCats">${categorias().map(c => `<option value="${esc(c)}">`).join('')}</datalist>
      <label>Se vende por</label><select id="lUni">${UNIDADES.map(u => `<option>${u}</option>`).join('')}</select>
    </div>
    <div class="acciones-modal"><button class="btn sec" id="lCancel">Cancelar</button><button class="btn ok" id="lOk">Agregar</button></div>`);
  $('#lGuardar').onchange = e => $('#lExtra').style.display = e.target.checked ? '' : 'none';
  $('#lCancel').onclick = cerrarModal;
  $('#lOk').onclick = () => {
    const nom = $('#lNom').value.trim(), pre = r2(parseFloat($('#lPre').value)), cant = parseFloat($('#lCant').value) || 1;
    if (!nom || !(pre > 0)) return toast('Escribe nombre y precio');
    const cat = $('#lCat').value.trim() || 'Otros', uni = $('#lUni').value, guardar = $('#lGuardar').checked;
    const seguir = () => {
      let p = { id: 'tmp' + Date.now(), nombre: nom, categoria: 'Otros', unidad: 'pieza', precio: pre };
      if (guardar) {
        const ya = catalogo.find(x => norm(x.nombre) === norm(nom));
        if (ya) { ya.precio = pre; p = ya; }
        else { p = { id: nuevoId(), nombre: nom, categoria: cat, unidad: uni, precio: pre }; catalogo.push(p); }
        guardarCatalogo(); renderCats(); renderGrid();
      }
      cerrarModal();
      if (p.unidad === 'kg') pedirImporte(p); else agregar(p, cant);
    };
    // Guardar en el catálogo es cambiar el catálogo: pide la clave de administración
    if (guardar && window.ADMIN_HASH && (window.PROTEGIDAS || []).includes('catalogo')) pedirClave(seguir);
    else seguir();
  };
};
$('#btnLibre').onclick = window.productoLibre;
function nuevoId() { return 'u' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }

/* ---------------- COBRAR ---------------- */
$('#btnCobrar').onclick = $('#btnCobrarMovil').onclick = () => { if (carrito.length) abrirCobro(); };
function abrirCobro() {
  const total = totalCarrito();
  let pagos = []; // {metodo, monto (pesos) | usd}
  let activo = -1;
  abrirModal(`<h2>Cobrar ${money(total)}</h2>
    <div class="sub">Toca cómo paga el cliente. Puedes combinar varias formas de pago.</div>
    <div class="metodos">
      <button data-m="efectivo">💵 Efectivo</button>
      <button data-m="dolares">💲 Dólares</button>
      <button data-m="transferencia">🏦 Transferencia</button>
      <button data-m="app1">💳 ${esc(ajustes.app1)}</button>
      <button data-m="app2">💳 ${esc(ajustes.app2)}</button>
    </div>
    <div id="pagos"></div>
    <div id="rapidosEf" class="rapidos" style="display:none"></div>
    <div class="estado-pago" id="estado"></div>
    <div class="acciones-modal"><button class="btn sec" id="pCancel">Regresar</button><button class="btn ok" id="pOk" disabled>✔ Terminar venta</button></div>`);

  const pagadoPesos = p => p.metodo === 'dolares' ? r2((p.usd || 0) * (parseFloat(ajustes.tc) || 0)) : r2(p.monto || 0);
  const calc = () => {
    const pagado = r2(pagos.reduce((s, p) => s + pagadoPesos(p), 0));
    const efectivo = r2(pagos.filter(p => p.metodo === 'efectivo' || p.metodo === 'dolares').reduce((s, p) => s + pagadoPesos(p), 0));
    const falta = r2(total - pagado), cambio = r2(pagado - total);
    return { pagado, efectivo, falta, cambio };
  };
  function pintarPagos() {
    $('#pagos').innerHTML = pagos.map((p, i) => `
      <div class="pago">
        <b>${esc(nombreMetodo(p.metodo))}${p.metodo === 'dolares' ? ' (USD)' : ''}</b>
        <input type="number" inputmode="decimal" min="0" step="0.5" data-i="${i}" value="${p.metodo === 'dolares' ? (p.usd || '') : (p.monto || '')}">
        <button class="icon-btn" data-x="${i}">✖</button>
        ${p.metodo === 'dolares' ? `<div class="eq">${ajustes.tc ? `= ${money(pagadoPesos(p))} (a $${ajustes.tc} por dólar)` : '⚠️ Falta poner el tipo de cambio en Ajustes'}</div>` : ''}
      </div>`).join('');
    $('#pagos').querySelectorAll('input').forEach(inp => {
      inp.oninput = () => { const p = pagos[inp.dataset.i]; const v = parseFloat(inp.value) || 0; if (p.metodo === 'dolares') p.usd = v; else p.monto = v; activo = +inp.dataset.i; pintarEstado(); const eq = inp.parentElement.querySelector('.eq'); if (eq && ajustes.tc) eq.textContent = `= ${money(pagadoPesos(p))} (a $${ajustes.tc} por dólar)`; };
      inp.onfocus = () => { activo = +inp.dataset.i; pintarRapidos(); };
    });
    pintarRapidos(); pintarEstado();
  }
  function pintarRapidos() {
    const p = pagos[activo], box = $('#rapidosEf');
    if (!p || p.metodo !== 'efectivo') { box.style.display = 'none'; return; }
    const otros = r2(pagos.reduce((s, q, i) => s + (i === activo ? 0 : pagadoPesos(q)), 0));
    const resta = Math.max(r2(total - otros), 0);
    const billetes = [20, 50, 100, 200, 500, 1000].filter(b => b > resta).slice(0, 4);
    box.style.display = 'flex';
    box.innerHTML = `<button data-v="${resta}">Exacto</button>` + billetes.map(b => `<button data-v="${b}">$${b}</button>`).join('');
    box.onclick = e => { const v = e.target.dataset.v; if (v === undefined) return; p.monto = +v; pintarPagos(); };
  }
  function pintarEstado() {
    const c = calc();
    const noEfectivo = r2(c.pagado - c.efectivo);
    let html = `<div><span>Total</span><b>${money(total)}</b></div><div><span>Pagado</span><b>${money(c.pagado)}</b></div>`;
    let ok = false;
    const sinTC = pagos.some(p => p.metodo === 'dolares') && !(parseFloat(ajustes.tc) > 0);
    if (sinTC) html += `<div class="falta"><span>Pon el tipo de cambio en Ajustes</span></div>`;
    else if (c.falta > 0.004) html += `<div class="falta"><span>Falta</span><span>${money(c.falta)}</span></div>`;
    else if (noEfectivo > total + 0.004) html += `<div class="falta"><span>Tarjeta/transferencia no pueden pasar del total</span></div>`;
    else { html += `<div class="cambio"><span>Cambio</span><span>${money(Math.max(c.cambio, 0))}</span></div>`; ok = true; }
    $('#estado').innerHTML = html; $('#pOk').disabled = !ok;
  }
  $('#modalBox .metodos').onclick = e => {
    const b = e.target.closest('button'); if (!b) return;
    const m = b.dataset.m; const resta = Math.max(calc().falta, 0);
    let p = pagos.find(x => x.metodo === m);
    if (!p) {
      p = { metodo: m };
      if (m === 'dolares') p.usd = 0; else p.monto = (m === 'efectivo' ? 0 : resta);
      if (m !== 'efectivo' && m !== 'dolares' && !resta) p.monto = 0;
      pagos.push(p);
    }
    activo = pagos.indexOf(p); pintarPagos();
    const inp = $(`#pagos input[data-i="${activo}"]`); if (inp) { inp.focus(); inp.select(); }
  };
  $('#pagos').onclick = e => { const x = e.target.dataset.x; if (x !== undefined) { pagos.splice(+x, 1); activo = -1; pintarPagos(); } };
  $('#pCancel').onclick = cerrarModal;
  $('#pOk').onclick = async () => {
    const c = calc();
    const venta = {
      folio: siguienteFolio(), fecha: hoyStr(), hora: new Date().toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit' }), ts: Date.now(),
      items: carrito.map(l => ({ ...l, cantidad: l.porImporte ? Math.round(l.cantidad * 1000) / 1000 : l.cantidad })),
      total, pagos: pagos.filter(p => pagadoPesos(p) > 0).map(p => p.metodo === 'dolares' ? { metodo: 'dolares', usd: r2(p.usd), monto: pagadoPesos(p) } : { metodo: p.metodo, monto: r2(p.monto) }),
      tc: parseFloat(ajustes.tc) || null, cambio: Math.max(c.cambio, 0), cancelada: false
    };
    try { await DB.put(venta); } catch (err) { return toast('No se pudo guardar la venta: ' + err.message, 5000); }
    ventas.push(venta);
    carrito = []; renderCarrito(); $('#carrito').classList.remove('abierto');
    ventaTerminada(venta);
  };
  pintarPagos();
}

function ventaTerminada(v) {
  abrirModal(`<div class="grande-ok">
      <div>✅ Venta #${v.folio} guardada</div>
      <div style="margin-top:10px">Cambio</div>
      <div class="cambio">${money(v.cambio)}</div>
    </div>
    <label>Enviar ticket por WhatsApp (opcional)</label>
    <input type="tel" id="wTel" inputmode="numeric" placeholder="Celular del cliente, 10 dígitos">
    <div class="acciones-modal">
      <button class="btn sec" id="wEnviar">📲 Enviar ticket</button>
      <button class="btn ok" id="wNueva">Nueva venta</button>
    </div>`);
  $('#wNueva').onclick = cerrarModal;
  $('#wEnviar').onclick = () => enviarTicket(v, $('#wTel').value);
}
function textoTicket(v) {
  const L = [];
  L.push(`*${ajustes.nombre}*`);
  L.push(`Ticket #${v.folio} · ${v.fecha.split('-').reverse().join('/')} ${v.hora}`);
  L.push('------------------------------');
  v.items.forEach(i => L.push(i.porImporte ? `${i.nombre} (${i.cantidad.toFixed(3)} kg)  ${money(i.importe)}` : `${i.cantidad} x ${i.nombre}  ${money(i.importe)}`));
  L.push('------------------------------');
  L.push(`*TOTAL: ${money(v.total)}*`);
  v.pagos.forEach(p => L.push(`${nombreMetodo(p.metodo)}: ${p.metodo === 'dolares' ? `US$${p.usd} (${money(p.monto)})` : money(p.monto)}`));
  if (v.cambio > 0) L.push(`Cambio: ${money(v.cambio)}`);
  if (v.cancelada) L.push('*VENTA CANCELADA*');
  if (ajustes.pie) L.push('', ajustes.pie);
  return L.join('\n');
}
function enviarTicket(v, tel) {
  let t = String(tel || '').replace(/\D/g, '');
  if (t && t.length === 10) t = '52' + t;
  if (t && t.length < 10) return toast('El número debe tener 10 dígitos');
  const url = `https://wa.me/${t}?text=${encodeURIComponent(textoTicket(v))}`;
  window.open(url, '_blank');
}

/* ================= VENTAS ================= */
$('#fechaVentas').value = hoyStr();
$('#fechaVentas').onchange = renderVentas;
function resumenDe(lista) {
  const act = lista.filter(v => !v.cancelada);
  const r = { n: act.length, total: 0, efectivo: 0, cambio: 0, usd: 0, usdPesos: 0, transferencia: 0, app1: 0, app2: 0, canceladas: lista.length - act.length };
  act.forEach(v => {
    r.total += v.total; r.cambio += v.cambio;
    v.pagos.forEach(p => {
      if (p.metodo === 'dolares') { r.usd += p.usd; r.usdPesos += p.monto; }
      else r[p.metodo] += p.monto;
    });
  });
  for (const k in r) if (typeof r[k] === 'number') r[k] = r2(r[k]);
  r.efectivoNeto = r2(r.efectivo - r.cambio);
  return r;
}
function renderVentas() {
  const f = $('#fechaVentas').value || hoyStr();
  const lista = ventas.filter(v => v.fecha === f).sort((a, b) => b.ts - a.ts);
  const r = resumenDe(lista);
  $('#resumen').innerHTML = `
    <div class="card total"><div class="k">Total vendido</div><div class="v">${money(r.total)}</div></div>
    <div class="card"><div class="k">Ventas</div><div class="v">${r.n}</div></div>
    <div class="card"><div class="k">Efectivo en caja (ya restado el cambio)</div><div class="v">${money(r.efectivoNeto)}</div></div>
    <div class="card"><div class="k">Dólares</div><div class="v">US$${r.usd}</div><div class="k">= ${money(r.usdPesos)}</div></div>
    <div class="card"><div class="k">Transferencia</div><div class="v">${money(r.transferencia)}</div></div>
    <div class="card"><div class="k">${esc(ajustes.app1)}</div><div class="v">${money(r.app1)}</div></div>
    <div class="card"><div class="k">${esc(ajustes.app2)}</div><div class="v">${money(r.app2)}</div></div>
    ${r.canceladas ? `<div class="card"><div class="k">Canceladas</div><div class="v">${r.canceladas}</div></div>` : ''}`;
  $('#listaVentas').innerHTML = lista.length ? `<table><thead><tr><th>#</th><th>Hora</th><th>Productos</th><th>Pago</th><th class="num">Total</th><th></th></tr></thead><tbody>
    ${lista.map(v => `<tr class="${v.cancelada ? 'cancelada' : ''}">
      <td>${v.folio}</td><td>${esc(v.hora)}</td>
      <td>${esc(v.items.map(i => i.nombre).join(', ').slice(0, 80))}</td>
      <td>${esc(v.pagos.map(p => nombreMetodo(p.metodo)).join(' + '))}</td>
      <td class="num"><b>${money(v.total)}</b></td>
      <td><button class="icon-btn" data-ver="${v.folio}">🔎</button></td></tr>`).join('')}
    </tbody></table>` : '<div class="vacio">No hay ventas este día.</div>';
}
$('#listaVentas').onclick = e => { const f = e.target.dataset.ver; if (f) verVenta(ventas.find(v => v.folio === +f)); };
function verVenta(v) {
  abrirModal(`<h2>Venta #${v.folio} ${v.cancelada ? '(CANCELADA)' : ''}</h2>
    <div class="sub">${v.fecha.split('-').reverse().join('/')} · ${esc(v.hora)}</div>
    <pre style="white-space:pre-wrap;font-family:inherit;background:var(--gris);padding:10px;border-radius:10px">${esc(textoTicket(v))}</pre>
    <label>Reenviar ticket por WhatsApp</label><input type="tel" id="vTel" inputmode="numeric" placeholder="10 dígitos">
    <div class="acciones-modal">
      ${v.cancelada ? '' : '<button class="btn danger" id="vCancelar">Cancelar venta</button>'}
      <button class="btn sec" id="vWa">📲 Enviar</button>
      <button class="btn ok" id="vCerrar">Cerrar</button>
    </div>`);
  $('#vCerrar').onclick = cerrarModal;
  $('#vWa').onclick = () => enviarTicket(v, $('#vTel').value);
  if (!v.cancelada) $('#vCancelar').onclick = () => confirmar(`¿Cancelar la venta #${v.folio} por ${money(v.total)}?`, async () => {
    v.cancelada = true; v.canceladaTs = Date.now(); await DB.put(v); renderVentas(); toast('Venta cancelada');
  }, 'Cancelar venta');
}

function libroVentas(lista, titulo) {
  const wb = XLSX.utils.book_new();
  const porDia = {};
  lista.forEach(v => (porDia[v.fecha] = porDia[v.fecha] || []).push(v));
  const resumen = Object.keys(porDia).sort().map(f => {
    const r = resumenDe(porDia[f]);
    return { 'Fecha': f, 'Núm. ventas': r.n, 'Total vendido': r.total, 'Efectivo recibido': r.efectivo, 'Cambio entregado': r.cambio, 'Efectivo en caja (neto)': r.efectivoNeto,
      'Dólares (USD)': r.usd, 'Dólares en pesos': r.usdPesos, 'Transferencia': r.transferencia, [ajustes.app1]: r.app1, [ajustes.app2]: r.app2, 'Ventas canceladas': r.canceladas };
  });
  const hojaVentas = lista.slice().sort((a, b) => a.ts - b.ts).map(v => {
    const m = k => r2(v.pagos.filter(p => p.metodo === k).reduce((s, p) => s + p.monto, 0));
    return { 'Folio': v.folio, 'Fecha': v.fecha, 'Hora': v.hora, 'Productos': v.items.map(i => i.porImporte ? `${i.nombre} ($${i.importe})` : `${i.cantidad} ${i.nombre}`).join(', '),
      'Total': v.total, 'Efectivo': m('efectivo'), 'Dólares (USD)': r2(v.pagos.filter(p => p.metodo === 'dolares').reduce((s, p) => s + p.usd, 0)), 'Dólares en pesos': m('dolares'), 'Tipo de cambio': v.tc || '',
      'Transferencia': m('transferencia'), [ajustes.app1]: m('app1'), [ajustes.app2]: m('app2'), 'Cambio': v.cambio, 'Estado': v.cancelada ? 'CANCELADA' : 'OK' };
  });
  const detalle = [];
  lista.slice().sort((a, b) => a.ts - b.ts).forEach(v => v.items.forEach(i => detalle.push({
    'Folio': v.folio, 'Fecha': v.fecha, 'Hora': v.hora, 'Producto': i.nombre, 'Categoría': i.categoria, 'Cantidad': i.cantidad, 'Unidad': i.unidad,
    'Precio': i.precio, 'Importe': i.importe, 'Estado': v.cancelada ? 'CANCELADA' : 'OK' })));
  const agg = {};
  lista.filter(v => !v.cancelada).forEach(v => v.items.forEach(i => {
    const a = agg[i.nombre] = agg[i.nombre] || { 'Producto': i.nombre, 'Categoría': i.categoria, 'Cantidad': 0, 'Unidad': i.unidad, 'Importe': 0 };
    a['Cantidad'] = Math.round((a['Cantidad'] + i.cantidad) * 1000) / 1000; a['Importe'] = r2(a['Importe'] + i.importe);
  }));
  const porProd = Object.values(agg).sort((a, b) => b['Importe'] - a['Importe']);
  const hoja = (rows, cols) => { const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{}]); ws['!cols'] = cols.map(w => ({ wch: w })); return ws; };
  XLSX.utils.book_append_sheet(wb, hoja(resumen, [12, 11, 14, 16, 15, 20, 13, 15, 14, 15, 15, 15]), 'Resumen');
  XLSX.utils.book_append_sheet(wb, hoja(hojaVentas, [7, 12, 8, 60, 11, 11, 12, 14, 12, 13, 14, 14, 10, 11]), 'Ventas');
  XLSX.utils.book_append_sheet(wb, hoja(porProd, [40, 22, 10, 9, 12]), 'Por producto');
  XLSX.utils.book_append_sheet(wb, hoja(detalle, [7, 12, 8, 40, 22, 10, 9, 10, 11, 11]), 'Detalle');
  return wb;
}
$('#btnExcelDia').onclick = () => {
  const f = $('#fechaVentas').value || hoyStr();
  const lista = ventas.filter(v => v.fecha === f);
  if (!lista.length) return toast('No hay ventas ese día');
  guardarArchivo(libroVentas(lista), `Ventas_${f}.xlsx`);
};
$('#btnExcelTodo').onclick = () => {
  if (!ventas.length) return toast('Todavía no hay ventas');
  guardarArchivo(libroVentas(ventas), `Ventas_todas_hasta_${hoyStr()}.xlsx`);
};

/* ================= CATÁLOGO ================= */
$('#buscarCat').addEventListener('input', renderCatalogo);
function renderCatalogo() {
  const q = norm($('#buscarCat').value);
  const lista = catalogo.map((p, i) => ({ p, i })).filter(({ p }) => !q || q.split(/\s+/).every(w => norm(p.nombre).includes(w) || norm(p.categoria).includes(w)));
  $('#tablaCat').innerHTML = `<p class="ayuda">${catalogo.length} productos en el catálogo${q ? ` · ${lista.length} encontrados` : ''}</p>
  <table><thead><tr><th>Producto</th><th>Categoría</th><th>Unidad</th><th class="num">Precio</th><th></th></tr></thead><tbody>
  ${lista.map(({ p }) => `<tr><td>${esc(p.nombre)}</td><td>${esc(p.categoria)}</td><td>${esc(p.unidad)}</td>
    <td class="num"><input class="precio" type="number" inputmode="decimal" min="0" step="0.5" data-pid="${esc(p.id)}" value="${p.precio}"></td>
    <td><button class="icon-btn" data-editar="${esc(p.id)}">✏️</button></td></tr>`).join('')}
  </tbody></table>`;
}
$('#tablaCat').addEventListener('change', e => {
  const id = e.target.dataset.pid; if (!id) return;
  const p = catalogo.find(x => x.id === id); const v = r2(parseFloat(e.target.value));
  if (!(v >= 0) || e.target.value === '') { e.target.value = p.precio; return toast('Precio no válido'); }
  p.precio = v; guardarCatalogo(); renderGrid(); toast(`Precio de ${p.nombre}: ${money(v)}`);
});
$('#tablaCat').addEventListener('click', e => { const id = e.target.dataset.editar; if (id) editarProducto(catalogo.find(x => x.id === id)); });
$('#btnNuevoProd').onclick = () => editarProducto(null);
function editarProducto(p) {
  const nuevo = !p;
  p = p || { nombre: '', categoria: catActiva !== 'Todos' ? catActiva : '', unidad: 'pieza', precio: '' };
  abrirModal(`<h2>${nuevo ? 'Agregar producto' : 'Editar producto'}</h2>
    <label>Nombre</label><input type="text" id="pNom" value="${esc(p.nombre)}">
    <label>Categoría</label><input type="text" id="pCat" list="dlCats2" value="${esc(p.categoria)}">
    <datalist id="dlCats2">${categorias().map(c => `<option value="${esc(c)}">`).join('')}</datalist>
    <label>Se vende por</label><select id="pUni">${UNIDADES.map(u => `<option ${u === p.unidad ? 'selected' : ''}>${u}</option>`).join('')}</select>
    <p class="ayuda">Si es "kg", al venderlo la cajera escribe el importe en pesos.</p>
    <label>Precio</label><input type="number" id="pPre" inputmode="decimal" min="0" step="0.5" value="${p.precio}">
    <div class="acciones-modal">
      ${nuevo ? '' : '<button class="btn danger" id="pDel">Borrar</button>'}
      <button class="btn sec" id="pCancel">Cancelar</button><button class="btn ok" id="pOk">Guardar</button>
    </div>`);
  $('#pCancel').onclick = cerrarModal;
  if (!nuevo) $('#pDel').onclick = () => confirmar(`¿Borrar "${p.nombre}" del catálogo?`, () => {
    catalogo = catalogo.filter(x => x !== p); guardarCatalogo(); renderCatalogo(); renderCats(); renderGrid(); toast('Producto borrado');
  }, 'Borrar');
  $('#pOk').onclick = () => {
    const nom = $('#pNom').value.trim(), cat = $('#pCat').value.trim() || 'Otros', uni = $('#pUni').value, pre = r2(parseFloat($('#pPre').value));
    if (!nom || !(pre >= 0) || $('#pPre').value === '') return toast('Escribe nombre y precio');
    const dup = catalogo.find(x => x !== p && norm(x.nombre) === norm(nom));
    if (dup) return toast('Ya existe un producto con ese nombre');
    Object.assign(p, { nombre: nom, categoria: cat, unidad: uni, precio: pre });
    if (nuevo) { p.id = nuevoId(); catalogo.push(p); }
    guardarCatalogo(); cerrarModal(); renderCatalogo(); renderCats(); renderGrid(); toast('Guardado');
  };
}

const COLS = ['Producto', 'Categoría', 'Precio', 'Unidad'];
function hojaCatalogo(rows) {
  const ws = XLSX.utils.json_to_sheet(rows, { header: COLS });
  ws['!cols'] = [{ wch: 42 }, { wch: 24 }, { wch: 10 }, { wch: 10 }]; return ws;
}
$('#btnPlantilla').onclick = () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, hojaCatalogo([
    { 'Producto': 'Cilantro', 'Categoría': 'Verduras', 'Precio': 10, 'Unidad': 'manojo' },
    { 'Producto': 'Kiwi', 'Categoría': 'Frutas', 'Precio': 65, 'Unidad': 'kg' },
    { 'Producto': 'Coca de lata', 'Categoría': 'Refrescos y aguas', 'Precio': 18, 'Unidad': 'pieza' }]), 'Productos');
  const ins = XLSX.utils.aoa_to_sheet([
    ['Cómo llenar la plantilla'], [''],
    ['1. Llena una fila por producto en la hoja "Productos". No cambies los títulos de las columnas.'],
    ['2. Producto: el nombre como quieres que aparezca en la caja.'],
    ['3. Categoría: el grupo donde aparece (ej. Frutas, Verduras, Quesos). Si no existe, se crea.'],
    ['4. Precio: solo el número, sin signo de pesos.'],
    ['5. Unidad: pieza, kg, manojo o paquete. Si es kg, en la caja se cobra escribiendo el importe en pesos.'],
    ['6. Si el producto ya existe (mismo nombre), se actualiza su precio, categoría y unidad. Si no existe, se agrega.'],
    ['7. Borra las filas de ejemplo antes de cargarla.']]);
  ins['!cols'] = [{ wch: 100 }];
  XLSX.utils.book_append_sheet(wb, ins, 'Instrucciones');
  guardarArchivo(wb, 'Plantilla_productos.xlsx');
};
$('#btnExportCat').onclick = () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, hojaCatalogo(catalogo.map(p => ({ 'Producto': p.nombre, 'Categoría': p.categoria, 'Precio': p.precio, 'Unidad': p.unidad }))), 'Productos');
  guardarArchivo(wb, `Catalogo_${hoyStr()}.xlsx`);
};
$('#btnCargarExcel').onclick = () => $('#fileExcel').click();
$('#fileExcel').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
    const nombreHoja = wb.SheetNames.find(n => norm(n) === 'productos') || wb.SheetNames[0];
    const filas = XLSX.utils.sheet_to_json(wb.Sheets[nombreHoja], { defval: '' });
    let nuevos = 0, act = 0; const errores = [];
    filas.forEach((row, idx) => {
      const r = {}; for (const k in row) r[norm(k)] = row[k];
      const nom = String(r['producto'] ?? r['nombre'] ?? '').trim();
      const preTxt = String(r['precio'] ?? '').replace(/[$,\s]/g, '');
      const pre = r2(parseFloat(preTxt));
      const cat = String(r['categoria'] ?? '').trim();
      let uni = norm(r['unidad'] ?? '');
      if (!nom && !preTxt) return;
      if (['pza', 'pz', 'piezas', ''].includes(uni)) uni = 'pieza';
      if (['kilo', 'kilos', 'kgs'].includes(uni)) uni = 'kg';
      if (!nom || !(pre >= 0) || preTxt === '') { errores.push(`Fila ${idx + 2}: falta nombre o precio`); return; }
      if (!UNIDADES.includes(uni)) { errores.push(`Fila ${idx + 2} (${nom}): unidad "${r['unidad']}" no válida`); return; }
      const ya = catalogo.find(x => norm(x.nombre) === norm(nom));
      if (ya) { ya.precio = pre; if (cat) ya.categoria = cat; ya.unidad = uni; act++; }
      else { catalogo.push({ id: nuevoId(), nombre: nom, categoria: cat || 'Otros', unidad: uni, precio: pre }); nuevos++; }
    });
    guardarCatalogo(); renderCatalogo(); renderCats(); renderGrid();
    abrirModal(`<h2>Excel cargado</h2><p>✅ ${nuevos} productos nuevos<br>🔄 ${act} productos actualizados</p>
      ${errores.length ? `<div class="aviso"><b>${errores.length} filas no se cargaron:</b><br>${errores.slice(0, 15).map(esc).join('<br>')}</div>` : ''}
      <div class="acciones-modal"><button class="btn ok" onclick="cerrarModal()">Listo</button></div>`);
  } catch (err) { toast('No pude leer el archivo: ' + err.message, 5000); }
};
window.cerrarModal = cerrarModal;

/* ================= AJUSTES ================= */
function renderAjustes() {
  $('#ajTC').value = ajustes.tc; $('#ajApp1').value = ajustes.app1; $('#ajApp2').value = ajustes.app2;
  $('#ajNombre').value = ajustes.nombre; $('#ajPie').value = ajustes.pie;
  $('#version').textContent = 'Versión ' + VERSION;
}
$('#btnGuardarAj').onclick = () => {
  ajustes = { tc: $('#ajTC').value, app1: $('#ajApp1').value.trim() || AJ_DEF.app1, app2: $('#ajApp2').value.trim() || AJ_DEF.app2, nombre: $('#ajNombre').value.trim() || AJ_DEF.nombre, pie: $('#ajPie').value.trim() };
  LS.set('pos_ajustes', ajustes); $('#nombreTienda').textContent = ajustes.nombre; toast('Ajustes guardados');
};
$('#btnRespaldo').onclick = () => {
  const data = JSON.stringify({ version: VERSION, fecha: new Date().toISOString(), catalogo, ajustes, ventas, folio: LS.get('pos_folio', 0) });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([data], { type: 'application/json' })); a.download = `Respaldo_caja_${hoyStr()}.json`;
  document.body.appendChild(a); a.click(); a.remove();
};
$('#btnRestaurar').onclick = () => $('#fileRespaldo').click();
$('#fileRespaldo').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try {
    const d = JSON.parse(await f.text());
    if (!Array.isArray(d.catalogo) || !Array.isArray(d.ventas)) throw new Error('archivo no es un respaldo');
    confirmar(`¿Reemplazar todo con el respaldo del ${String(d.fecha).slice(0, 10)}? (${d.catalogo.length} productos, ${d.ventas.length} ventas)`, async () => {
      catalogo = d.catalogo; guardarCatalogo(); ajustes = Object.assign({}, AJ_DEF, d.ajustes); LS.set('pos_ajustes', ajustes); LS.set('pos_folio', d.folio || 0);
      await DB.clear(); for (const v of d.ventas) await DB.put(v); ventas = d.ventas;
      renderCats(); renderGrid(); renderAjustes(); toast('Respaldo restaurado');
    }, 'Reemplazar');
  } catch (err) { toast('No pude leer el respaldo: ' + err.message, 5000); }
};
$('#btnCatOriginal').onclick = () => confirmar('¿Volver al catálogo original? Se pierden los productos y precios que hayas cambiado (las ventas no se borran).', () => {
  catalogo = JSON.parse(JSON.stringify(window.CATALOGO_INICIAL)); guardarCatalogo(); renderCats(); renderGrid(); toast('Catálogo original restaurado');
}, 'Sí, volver');

/* ================= PIN ================= */
async function sha(t) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode('cauca:' + t)); return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, '0')).join(''); }
function teclaPin(onCompleto) {
  let v = '';
  $('#pinTec').style.display = '';
  $('#pinTec').innerHTML = ['1','2','3','4','5','6','7','8','9','','0','⌫'].map(k => `<button data-k="${k}" ${k ? '' : 'disabled style="visibility:hidden"'}>${k}</button>`).join('');
  const pintar = () => $('#pinVis').textContent = '•'.repeat(v.length) || ' ';
  pintar();
  $('#pinTec').onclick = async e => {
    const k = e.target.dataset.k; if (k === undefined || k === '') return;
    v = k === '⌫' ? v.slice(0, -1) : v + k; pintar();
    if (await onCompleto(v)) return;
    if (v.length >= 10) { v = ''; pintar(); toast('Clave incorrecta'); }
  };
}
// PIN de la caja: se pide una vez por equipo
function candado() {
  if (!window.PIN_HASH || LS.get('pos_pin_ok', '') === window.PIN_HASH) return;
  const c = $('#candado'); c.classList.remove('hidden');
  $('#candadoTxt').textContent = 'Escribe el PIN de la caja';
  $('#pinCancel').style.display = 'none';
  teclaPin(async v => {
    if (v.length >= 4 && await sha(v) === window.PIN_HASH) { LS.set('pos_pin_ok', window.PIN_HASH); c.classList.add('hidden'); return true; }
    return false;
  });
}
// Clave de administración: se pide cada vez que se entra a una sección protegida
function pedirClave(onOk) {
  const c = $('#candado'); c.classList.remove('hidden');
  $('#candadoTxt').textContent = '🔒 Clave de administración';
  $('#pinCancel').style.display = '';
  $('#pinCancel').onclick = () => c.classList.add('hidden');
  teclaPin(async v => {
    if (v.length >= 4 && await sha('admin:' + v) === window.ADMIN_HASH) { c.classList.add('hidden'); onOk(); return true; }
    return false;
  });
}
candado();
$('#btnBloquear').onclick = () => mostrarTab('vender');

/* ================= INICIO ================= */
(async function init() {
  $('#nombreTienda').textContent = ajustes.nombre;
  renderCats(); renderGrid(); renderCarrito();
  try { await DB.open(); ventas = await DB.all(); } catch (err) { toast('Error al abrir las ventas guardadas: ' + err.message, 6000); }
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => {});
})();
