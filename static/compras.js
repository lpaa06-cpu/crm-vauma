// ═══════════════════════════════════════════════════════════════
// MÓDULO: COMPRAS — pedidos de materiales y órdenes de compra
// Usa la variable global `session` y la función `fmt` de index.html.
// ═══════════════════════════════════════════════════════════════
(function(){
const UNIDADES = ["unid","m","m2","m3","kg","qq","saco","galón","litro","caja","rollo","lámina","global"];
const EST_PEDIDO = {pendiente:["⏳ Pendiente","#f59e0b"],aprobado:["✅ Aprobado","#22c55e"],rechazado:["✖ Rechazado","#ef4444"],
  en_oc:["🧾 En OC","#7ECFE0"],recibido:["📦 Recibido","#AAAAAA"],cancelado:["Cancelado","#666666"]};
const EST_OC = {pendiente:["⏳ Por aprobar","#f59e0b"],por_aprobar_fin:["💳 Por aprobar financiero","#fcd34d"],aprobada:["✅ Aprobada","#22c55e"],rechazada:["✖ Rechazada","#ef4444"],
  recibida:["📦 Recibida","#7ECFE0"],anulada:["Anulada","#666666"]};

const C = {proyecto:null, pedidos:[], ordenes:[], proveedores:[], resumen:null, tab:null};

const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const money = n => "₡" + Number(n||0).toLocaleString("es-CR",{minimumFractionDigits:0,maximumFractionDigits:2});
const fechaCorta = f => f ? new Date(String(f).slice(0,10)+"T12:00:00").toLocaleDateString("es-CR",{day:"2-digit",month:"short",year:"numeric"}) : "—";
const esAdmin = () => session.rol === "admin_principal";
const tiene = m => esAdmin() || (session.modulos||[]).includes(m);
const puedePedir = () => tiene("pedidos_materiales") || tiene("ordenes_compra");
const puedeOC = () => tiene("ordenes_compra");
const esFinanciero = () => tiene("aprobacion_financiera");
const puedeVerOC = () => puedeOC() || esFinanciero();
const badge = ([txt,color]) => `<span style="font-size:10px;font-weight:700;padding:2px 8px;border-radius:10px;border:1px solid ${color};color:${color};white-space:nowrap">${txt}</span>`;
const lbl = t => `<div style="font-size:10px;color:var(--text3);margin-bottom:4px">${t}</div>`;
const caja = (titulo, html) => `<div style="background:var(--bg3);border:1px solid var(--border);border-radius:8px;padding:14px;margin-bottom:16px">
  <div style="font-size:11px;color:var(--text3);letter-spacing:1px;text-transform:uppercase;margin-bottom:12px">${titulo}</div>${html}</div>`;

async function api(url, opts){
  const o = opts ? {method:opts.method||"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(opts.body||{})} : {};
  const res = await fetch(url, o);
  let data = null; try { data = await res.json(); } catch(e) {}
  if(!res.ok || (data && data.ok === false)) throw new Error((data && (data.msg||data.error)) || ("Error " + res.status));
  return data;
}

function proyectoActual(){ return (session.proyectos||[]).find(p => p.codigo === C.proyecto); }
function partidasOptions(sel){
  const p = proyectoActual();
  return (p ? p.partidas : []).map(pt => `<option value="${esc(pt.codigo)}" ${pt.codigo==sel?"selected":""}>${esc(pt.codigo)} — ${esc(pt.nombre)}</option>`).join("");
}

// ── Modal ───────────────────────────────────────────────────────
function crearModal(){
  if(document.getElementById("modal-compras-overlay")) return;
  const div = document.createElement("div");
  div.className = "modal-overlay"; div.id = "modal-compras-overlay";
  div.style.alignItems = "flex-start"; div.style.paddingTop = "20px";
  div.innerHTML = `
  <div class="modal" style="max-width:980px;max-height:92vh">
    <div class="modal-header">
      <div class="modal-title">🧱 Compras</div>
      <div style="display:flex;gap:8px;align-items:center">
        <select class="input-obra" id="compras-proyecto-sel" style="width:240px;font-size:12px"></select>
        <button class="modal-close" id="compras-cerrar">×</button>
      </div>
    </div>
    <div class="modal-body" style="padding:16px">
      <div class="obra-tabs" id="compras-tabs">
        <div class="obra-tab" data-tab="pedidos">📋 Pedidos de materiales</div>
        <div class="obra-tab" data-tab="ordenes">🧾 Órdenes de compra</div>
        <div class="obra-tab" data-tab="resumen">📊 Por partida</div>
        <div class="obra-tab" data-tab="proveedores">🏪 Proveedores</div>
      </div>
      <div id="compras-contenido"></div>
    </div>
  </div>`;
  document.body.appendChild(div);
  div.querySelector("#compras-cerrar").onclick = () => div.classList.remove("open");
  div.querySelector("#compras-proyecto-sel").onchange = e => { C.proyecto = e.target.value; cargarTodo(); };
  div.querySelectorAll("#compras-tabs .obra-tab").forEach(t => t.onclick = () => cambiarTab(t.dataset.tab));
}

async function abrirModalCompras(){
  crearModal();
  document.getElementById("modal-compras-overlay").classList.add("open");
  if(!session.proyectos || !session.proyectos.length){
    try { session.proyectos = await (await fetch("/api/proyectos")).json(); } catch(e) {}
  }
  const sel = document.getElementById("compras-proyecto-sel");
  sel.innerHTML = (session.proyectos||[]).map(p => `<option value="${esc(p.codigo)}">${esc(p.nombre)}</option>`).join("");
  const actual = (session.proyectos||[])[session.proyectoActual||0];
  C.proyecto = C.proyecto && (session.proyectos||[]).some(p=>p.codigo===C.proyecto) ? C.proyecto : (actual ? actual.codigo : sel.value);
  sel.value = C.proyecto;
  document.querySelector('#compras-tabs [data-tab="ordenes"]').style.display = puedeVerOC() ? "" : "none";
  document.querySelector('#compras-tabs [data-tab="resumen"]').style.display = puedeVerOC() ? "" : "none";
  document.querySelector('#compras-tabs [data-tab="proveedores"]').style.display = puedeOC() ? "" : "none";
  const tabIni = !puedePedir() && esFinanciero() ? "ordenes" : "pedidos";
  cambiarTab(C.tab && (C.tab==="pedidos" || (C.tab==="proveedores" ? puedeOC() : puedeVerOC())) ? C.tab : tabIni, false);
  cargarTodo();
}

function cambiarTab(tab, render=true){
  C.tab = tab;
  document.querySelectorAll("#compras-tabs .obra-tab").forEach(t => t.classList.toggle("active", t.dataset.tab === tab));
  if(render) renderTab();
}

async function cargarTodo(){
  const cont = document.getElementById("compras-contenido");
  if(!C.proyecto){ cont.innerHTML = `<div style="padding:24px;color:var(--text3);text-align:center">Sin proyectos</div>`; return; }
  cont.innerHTML = `<div class="loading"><div class="spinner"></div> Cargando...</div>`;
  try {
    const cod = encodeURIComponent(C.proyecto);
    const [pedidos, ordenes, proveedores, resumen] = await Promise.all([
      api(`/api/compras/pedidos/${cod}`),
      puedeVerOC() ? api(`/api/compras/ordenes/${cod}`) : Promise.resolve([]),
      puedeOC() ? api(`/api/compras/proveedores?todos=1`) : Promise.resolve([]),
      puedeVerOC() ? api(`/api/compras/resumen/${cod}`) : Promise.resolve(null),
    ]);
    Object.assign(C, {pedidos, ordenes, proveedores, resumen});
    renderTab();
  } catch(e){
    cont.innerHTML = `<div style="padding:24px;color:var(--red2);text-align:center">${esc(e.message)}</div>`;
  }
}

function renderTab(){
  const cont = document.getElementById("compras-contenido");
  if(C.tab === "pedidos") cont.innerHTML = renderPedidos();
  else if(C.tab === "ordenes") cont.innerHTML = renderOrdenes();
  else if(C.tab === "resumen") cont.innerHTML = renderResumen();
  else cont.innerHTML = renderProveedores();
  if(C.tab === "ordenes") recalcularOC();
}

// ── Líneas de materiales (formularios) ──────────────────────────
function filaItem(it, conPrecio){
  it = it || {};
  const unidades = UNIDADES.includes(it.unidad||"unid") ? UNIDADES : [it.unidad, ...UNIDADES];
  return `<div class="cmp-item" style="display:grid;grid-template-columns:${conPrecio?"1fr 90px 80px 110px 110px 28px":"1fr 100px 90px 28px"};gap:6px;margin-bottom:6px;align-items:center">
    <input class="input-obra cmp-desc" placeholder="Material (ej: Cemento gris 50kg)" value="${esc(it.descripcion)}">
    <select class="input-obra cmp-unidad">${unidades.map(u=>`<option ${u===(it.unidad||"unid")?"selected":""}>${esc(u)}</option>`).join("")}</select>
    <input class="input-obra cmp-cant" type="number" min="0" step="any" placeholder="Cant." value="${it.cantidad ?? ""}" ${conPrecio?'oninput="Compras.recalcularOC()"':""}>
    ${conPrecio ? `<input class="input-obra cmp-precio" type="number" min="0" step="any" placeholder="Precio unit." value="${it.precio_unitario ?? ""}" oninput="Compras.recalcularOC()">
    <div class="cmp-total" style="font-family:var(--mono);font-size:12px;text-align:right;color:var(--text2)">₡0</div>` : ""}
    <button class="btn-obra" style="padding:4px 8px" title="Quitar" onclick="this.parentElement.remove();Compras.recalcularOC()">×</button>
  </div>`;
}
function agregarFila(contId, conPrecio){
  document.getElementById(contId).insertAdjacentHTML("beforeend", filaItem({}, conPrecio));
}
function leerItems(contId, conPrecio){
  return [...document.querySelectorAll(`#${contId} .cmp-item`)].map(r => {
    const it = {descripcion: r.querySelector(".cmp-desc").value.trim(), unidad: r.querySelector(".cmp-unidad").value,
                cantidad: r.querySelector(".cmp-cant").value};
    if(conPrecio) it.precio_unitario = r.querySelector(".cmp-precio").value;
    return it;
  }).filter(it => it.descripcion);
}

// ── Pedidos ─────────────────────────────────────────────────────
function renderPedidos(){
  let html = "";
  if(puedePedir()){
    html += caja("Nuevo pedido de materiales", `
      <div style="display:grid;grid-template-columns:2fr 1fr 1fr;gap:10px;margin-bottom:10px">
        <div>${lbl("PARTIDA *")}<select id="ped-partida" class="input-obra">${partidasOptions()}</select></div>
        <div>${lbl("¿PARA CUÁNDO?")}<input type="date" id="ped-fecha" class="input-obra"></div>
        <div>${lbl("PRIORIDAD")}<select id="ped-prioridad" class="input-obra"><option value="normal">Normal</option><option value="urgente">🔴 Urgente</option></select></div>
      </div>
      ${lbl("MATERIALES *")}
      <div id="ped-items">${filaItem({},false)}${filaItem({},false)}</div>
      <button class="btn-obra" onclick="Compras.agregarFila('ped-items',false)" style="margin-bottom:10px">+ Agregar línea</button>
      <div>${lbl("NOTAS")}<input id="ped-notas" class="input-obra" placeholder="Ej: entregar en bodega del proyecto, marca preferida..."></div>
      <div style="display:flex;justify-content:flex-end;margin-top:10px"><button class="btn-obra-primary" onclick="Compras.guardarPedido()">Enviar pedido</button></div>`);
  }
  if(!C.pedidos.length) return html + `<div style="text-align:center;padding:24px;color:var(--text3)">Sin pedidos en este proyecto</div>`;
  const pend = C.pedidos.filter(p => p.estado === "pendiente").length;
  if(pend && esAdmin()) html += `<div style="background:rgba(245,158,11,0.1);border:1px solid rgba(245,158,11,0.3);border-radius:8px;padding:10px 14px;margin-bottom:12px;font-size:12px;color:var(--yellow3)">Tenés ${pend} pedido(s) esperando tu aprobación.</div>`;
  return html + C.pedidos.map(renderPedido).join("");
}

function renderPedido(p){
  const acciones = [];
  if(esAdmin() && p.estado === "pendiente"){
    acciones.push(`<button class="btn-obra-primary" onclick="Compras.revisarPedido(${p.id},'aprobar')">✓ Aprobar</button>`);
    acciones.push(`<button class="btn-obra" onclick="Compras.revisarPedido(${p.id},'rechazar')">Rechazar</button>`);
  }
  if(puedeOC() && p.estado === "aprobado")
    acciones.push(`<button class="btn-obra-primary" onclick="Compras.nuevaOCdesdePedido(${p.id})">🧾 Generar orden de compra</button>`);
  if(["pendiente","aprobado"].includes(p.estado) && (esAdmin() || p.solicitado_por === session.usuario))
    acciones.push(`<button class="btn-obra" onclick="Compras.cancelarPedido(${p.id})">Cancelar</button>`);
  return `<div style="border:1px solid var(--border);border-radius:8px;padding:12px 14px;margin-bottom:10px;background:var(--bg2)">
    <div style="display:flex;justify-content:space-between;gap:10px;align-items:center;margin-bottom:8px;flex-wrap:wrap">
      <div><b style="color:var(--text)">Pedido #${p.id}</b> <span style="color:var(--text2);font-size:12px">· ${esc(p.partida_codigo)} — ${esc(p.partida_nombre)}</span>
        ${p.prioridad==="urgente"?' <span style="color:var(--red2);font-size:11px;font-weight:700">🔴 URGENTE</span>':""}</div>
      ${badge(EST_PEDIDO[p.estado]||[p.estado,"#aaa"])}
    </div>
    <div style="font-size:11px;color:var(--text3);margin-bottom:8px">Pidió ${esc(p.solicitado_por)} el ${fechaCorta(p.creado_en)}${p.fecha_requerida?` · Para el ${fechaCorta(p.fecha_requerida)}`:""}${p.revisado_por?` · Revisó ${esc(p.revisado_por)}`:""}</div>
    <table style="width:100%;font-size:12px;border-collapse:collapse">${p.items.map(it=>`<tr style="border-top:1px solid var(--border)"><td style="padding:4px 0;color:var(--text)">${esc(it.descripcion)}</td><td style="text-align:right;color:var(--text2);font-family:var(--mono);white-space:nowrap">${Number(it.cantidad).toLocaleString("es-CR")} ${esc(it.unidad)}</td></tr>`).join("")}</table>
    ${p.notas?`<div style="font-size:12px;color:var(--text2);margin-top:6px">📝 ${esc(p.notas)}</div>`:""}
    ${p.motivo?`<div style="font-size:12px;color:var(--red3);margin-top:6px">Motivo: ${esc(p.motivo)}</div>`:""}
    ${p.ordenes&&p.ordenes.length?`<div style="font-size:11px;color:var(--green3);margin-top:6px">${p.ordenes.map(o=>`${esc(o.numero)} (${esc(o.estado)})`).join(" · ")}</div>`:""}
    ${acciones.length?`<div style="display:flex;gap:6px;justify-content:flex-end;margin-top:10px">${acciones.join("")}</div>`:""}
  </div>`;
}

async function guardarPedido(){
  try {
    const body = {proyecto_codigo:C.proyecto, partida_codigo:document.getElementById("ped-partida").value,
      fecha_requerida:document.getElementById("ped-fecha").value, prioridad:document.getElementById("ped-prioridad").value,
      notas:document.getElementById("ped-notas").value, items:leerItems("ped-items",false)};
    if(!body.items.length) return alert("Agregá al menos un material.");
    const r = await api("/api/compras/pedidos", {body});
    alert(`Pedido #${r.id} enviado. Queda pendiente de aprobación.`);
    cargarTodo();
  } catch(e){ alert("Error: " + e.message); }
}

async function revisarPedido(id, accion){
  let motivo = "";
  if(accion === "rechazar"){ motivo = prompt("Motivo del rechazo:"); if(!motivo || !motivo.trim()) return; }
  try { await api(`/api/compras/pedidos/${id}/revisar`, {body:{accion, motivo}}); cargarTodo(); }
  catch(e){ alert("Error: " + e.message); }
}

async function cancelarPedido(id){
  if(!confirm(`¿Cancelar el pedido #${id}?`)) return;
  try { await api(`/api/compras/pedidos/${id}/cancelar`, {body:{}}); cargarTodo(); }
  catch(e){ alert("Error: " + e.message); }
}

// ── Órdenes de compra ───────────────────────────────────────────
function renderOrdenes(prefill){
  const activos = C.proveedores.filter(p => p.activo);
  const aprobados = C.pedidos.filter(p => p.estado === "aprobado");
  prefill = prefill || {};
  let html = "";
  const finPend = C.ordenes.filter(o => o.estado === "por_aprobar_fin" && o.aprobado_por !== session.usuario).length;
  if(finPend && esFinanciero()) html += `<div style="background:rgba(245,158,11,0.1);border:1px solid rgba(245,158,11,0.3);border-radius:8px;padding:10px 14px;margin-bottom:12px;font-size:12px;color:var(--yellow3)">Hay ${finPend} orden(es) esperando tu aprobación financiera.</div>`;
  if(puedeOC()) html += caja("Nueva orden de compra", activos.length ? `
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:10px">
      <div>${lbl("DESDE PEDIDO APROBADO")}<select id="oc-pedido" class="input-obra" onchange="Compras.nuevaOCdesdePedido(this.value)">
        <option value="">— Sin pedido —</option>${aprobados.map(p=>`<option value="${p.id}" ${p.id==prefill.pedido_id?"selected":""}>#${p.id} · ${esc(p.partida_nombre)} · ${p.items.length} línea(s)</option>`).join("")}</select></div>
      <div>${lbl("PARTIDA *")}<select id="oc-partida" class="input-obra" onchange="Compras.recalcularOC()" ${prefill.pedido_id?"disabled":""}>${partidasOptions(prefill.partida_codigo)}</select></div>
      <div>${lbl("PROVEEDOR *")}<select id="oc-proveedor" class="input-obra"><option value="">— Elegir —</option>${activos.map(p=>`<option value="${p.id}">${esc(p.nombre)}</option>`).join("")}</select></div>
      <div>${lbl("FECHA DE ENTREGA")}<input type="date" id="oc-entrega" class="input-obra" value="${esc(prefill.fecha_entrega||"")}"></div>
      <div>${lbl("CONDICIONES DE PAGO")}<input id="oc-condiciones" class="input-obra" placeholder="Contado, crédito 30 días..."></div>
      <div>${lbl("LUGAR DE ENTREGA")}<input id="oc-lugar" class="input-obra" placeholder="Dirección del proyecto"></div>
    </div>
    ${lbl("MATERIALES Y PRECIOS *")}
    <div id="oc-items">${(prefill.items && prefill.items.length ? prefill.items : [{}]).map(it=>filaItem(it,true)).join("")}</div>
    <button class="btn-obra" onclick="Compras.agregarFila('oc-items',true)" style="margin-bottom:10px">+ Agregar línea</button>
    <div style="display:grid;grid-template-columns:1fr 120px;gap:10px;align-items:end">
      <div>${lbl("NOTAS PARA EL PROVEEDOR")}<input id="oc-notas" class="input-obra" value="${esc(prefill.notas||"")}"></div>
      <div>${lbl("IVA %")}<input id="oc-iva" type="number" min="0" max="100" step="any" class="input-obra" value="13" oninput="Compras.recalcularOC()"></div>
    </div>
    <div id="oc-totales" style="margin-top:10px;font-size:12px;color:var(--text2);text-align:right;font-family:var(--mono)"></div>
    <div id="oc-alerta" style="margin-top:6px;font-size:12px;color:var(--yellow3);text-align:right"></div>
    <div style="display:flex;justify-content:flex-end;margin-top:10px"><button class="btn-obra-primary" onclick="Compras.guardarOC()">${esAdmin()?"Aprobar y enviar a financiero":"Enviar a aprobación"}</button></div>`
    : `<div style="font-size:12px;color:var(--text2)">Primero agregá al menos un proveedor en la pestaña <b>Proveedores</b>.</div>`);
  if(!C.ordenes.length) return html + `<div style="text-align:center;padding:24px;color:var(--text3)">Sin órdenes de compra en este proyecto</div>`;
  return html + C.ordenes.map(renderOrden).join("");
}

function renderOrden(o){
  const acc = [`<a class="btn-obra" href="/api/compras/ordenes/${o.id}/pdf" target="_blank" style="text-decoration:none">📄 PDF</a>`];
  if(esAdmin() && o.estado === "pendiente"){
    acc.push(`<button class="btn-obra-primary" onclick="Compras.revisarOC(${o.id},'aprobar')">✓ Aprobar</button>`);
    acc.push(`<button class="btn-obra" onclick="Compras.revisarOC(${o.id},'rechazar')">Rechazar</button>`);
  }
  if(esFinanciero() && o.estado === "por_aprobar_fin"){
    if(o.aprobado_por !== session.usuario)
      acc.push(`<button class="btn-obra-primary" onclick="Compras.revisarOC(${o.id},'aprobar')">💳 Aprobación financiera</button>`);
    acc.push(`<button class="btn-obra" onclick="Compras.revisarOC(${o.id},'rechazar')">Rechazar</button>`);
  }
  if(o.estado === "aprobada" && (puedeOC() || tiene("pedidos_materiales"))) acc.push(`<button class="btn-obra-primary" onclick="Compras.recibirOC(${o.id})">📦 Marcar recibida</button>`);
  if(esAdmin() && ["pendiente","por_aprobar_fin","aprobada"].includes(o.estado)) acc.push(`<button class="btn-obra" onclick="Compras.anularOC(${o.id})">Anular</button>`);
  return `<div style="border:1px solid var(--border);border-radius:8px;padding:12px 14px;margin-bottom:10px;background:var(--bg2)">
    <div style="display:flex;justify-content:space-between;gap:10px;align-items:center;flex-wrap:wrap">
      <div><b style="color:var(--brand);font-family:var(--mono)">${esc(o.numero)}</b> <span style="color:var(--text)">· ${esc(o.proveedor_nombre)}</span>
        <span style="color:var(--text2);font-size:12px">· ${esc(o.partida_codigo)} — ${esc(o.partida_nombre)}</span></div>
      <div style="display:flex;gap:10px;align-items:center"><b style="font-family:var(--mono);color:var(--text)">${money(o.total)}</b>${badge(EST_OC[o.estado]||[o.estado,"#aaa"])}</div>
    </div>
    <div style="font-size:11px;color:var(--text3);margin-top:4px">${fechaCorta(o.fecha)} · ${o.items.length} línea(s) · Elaboró ${esc(o.creado_por)}${o.aprobado_por?` · Aprobó ${esc(o.aprobado_por)}`:""}${o.aprobado_fin_por?` · Aprob. financiera ${esc(o.aprobado_fin_por)}`:""}${o.fecha_entrega?` · Entrega ${fechaCorta(o.fecha_entrega)}`:""}${o.pedido_id?` · Pedido #${o.pedido_id}`:""}${o.recibido_por?` · Recibió ${esc(o.recibido_por)} el ${fechaCorta(o.recibido_en)}`:""}</div>
    ${o.motivo?`<div style="font-size:12px;color:var(--red3);margin-top:6px">Motivo${o.rechazado_por?` (${esc(o.rechazado_por)})`:""}: ${esc(o.motivo)}</div>`:""}
    ${o.estado==="recibida"?`<div style="font-size:11px;color:var(--text3);margin-top:6px">Recordá registrar el gasto en Control de Obra → Gastos con la factura.</div>`:""}
    <div style="display:flex;gap:6px;justify-content:flex-end;margin-top:10px">${acc.join("")}</div>
  </div>`;
}

function saldoPartida(cod){
  const p = proyectoActual(); const r = C.resumen;
  if(!p || !r) return null;
  const pt = p.partidas.find(x => x.codigo == cod); const rr = r.partidas.find(x => x.codigo == cod);
  if(!pt || !rr) return null;
  // Disponible = presupuesto − lo ya gastado − lo comprometido en OC aprobadas aún no recibidas
  return pt.presupuesto - (pt.gastado||0) - rr.por_recibir;
}

function recalcularOC(){
  const cont = document.getElementById("oc-items"); if(!cont) return;
  let sub = 0;
  cont.querySelectorAll(".cmp-item").forEach(r => {
    const t = (parseFloat(r.querySelector(".cmp-cant").value)||0) * (parseFloat(r.querySelector(".cmp-precio").value)||0);
    sub += t; r.querySelector(".cmp-total").textContent = money(t);
  });
  const ivaPct = parseFloat(document.getElementById("oc-iva").value)||0;
  const iva = sub*ivaPct/100, total = sub+iva;
  document.getElementById("oc-totales").innerHTML = `Subtotal ${money(sub)} · IVA ${money(iva)} · <b style="color:var(--brand);font-size:14px">Total ${money(total)}</b>`;
  const saldo = saldoPartida(document.getElementById("oc-partida").value);
  document.getElementById("oc-alerta").textContent = (saldo !== null && total > saldo)
    ? `⚠ Esta orden supera el disponible de la partida (${money(saldo)}).` : "";
}

function nuevaOCdesdePedido(id){
  const p = C.pedidos.find(x => x.id == id);
  cambiarTab("ordenes", false);
  document.getElementById("compras-contenido").innerHTML = renderOrdenes(p ? {pedido_id:p.id, partida_codigo:p.partida_codigo,
    fecha_entrega:(p.fecha_requerida||"").slice(0,10), notas:p.notas, items:p.items.map(it=>({descripcion:it.descripcion,unidad:it.unidad,cantidad:it.cantidad}))} : {});
  recalcularOC();
  document.getElementById("modal-compras-overlay").querySelector(".modal").scrollTop = 0;
}

async function guardarOC(){
  try {
    const body = {proyecto_codigo:C.proyecto, pedido_id:document.getElementById("oc-pedido").value||null,
      partida_codigo:document.getElementById("oc-partida").value, proveedor_id:document.getElementById("oc-proveedor").value,
      fecha_entrega:document.getElementById("oc-entrega").value, condiciones_pago:document.getElementById("oc-condiciones").value,
      lugar_entrega:document.getElementById("oc-lugar").value, notas:document.getElementById("oc-notas").value,
      iva_pct:document.getElementById("oc-iva").value, items:leerItems("oc-items",true)};
    if(!body.proveedor_id) return alert("Elegí el proveedor.");
    if(!body.items.length) return alert("Agregá al menos un material.");
    const alerta = document.getElementById("oc-alerta").textContent;
    if(alerta && !confirm(alerta + "\n\n¿Emitirla de todas formas?")) return;
    const r = await api("/api/compras/ordenes", {body});
    alert(r.estado === "por_aprobar_fin" ? `Orden ${r.numero} por ${money(r.total)} aprobada por vos. Queda esperando la aprobación financiera.` : `Orden ${r.numero} enviada a aprobación.`);
    await cargarTodo();
  } catch(e){ alert("Error: " + e.message); }
}

async function revisarOC(id, accion){
  let motivo = "";
  if(accion === "rechazar"){ motivo = prompt("Motivo del rechazo:"); if(!motivo || !motivo.trim()) return; }
  try { await api(`/api/compras/ordenes/${id}/revisar`, {body:{accion, motivo}}); cargarTodo(); }
  catch(e){ alert("Error: " + e.message); }
}
async function recibirOC(id){
  const nota = prompt("¿Se recibió el material? Nota opcional (ej: faltaron 5 sacos):", "");
  if(nota === null) return;
  try { await api(`/api/compras/ordenes/${id}/recibir`, {body:{nota}}); cargarTodo(); }
  catch(e){ alert("Error: " + e.message); }
}
async function anularOC(id){
  const motivo = prompt("Motivo de la anulación:"); if(!motivo || !motivo.trim()) return;
  try { await api(`/api/compras/ordenes/${id}/anular`, {body:{motivo}}); cargarTodo(); }
  catch(e){ alert("Error: " + e.message); }
}

// ── Resumen por partida ─────────────────────────────────────────
function renderResumen(){
  const r = C.resumen, p = proyectoActual();
  if(!r || !p) return `<div style="padding:24px;color:var(--text3);text-align:center">Sin datos</div>`;
  const filas = r.partidas.map(x => {
    const pt = p.partidas.find(y => y.codigo == x.codigo) || {};
    const disp = x.presupuesto - (pt.gastado||0) - x.por_recibir;
    return `<tr style="border-top:1px solid var(--border)">
      <td style="padding:6px 4px;color:var(--text2);font-family:var(--mono)">${esc(x.codigo)}</td><td style="color:var(--text)">${esc(x.nombre)}</td>
      <td class="n">${money(x.presupuesto)}</td><td class="n">${money(pt.gastado||0)}</td>
      <td class="n" style="color:var(--yellow3)">${x.por_aprobar?money(x.por_aprobar):"—"}</td>
      <td class="n" style="color:var(--green3)">${x.por_recibir?money(x.por_recibir):"—"}</td>
      <td class="n">${x.recibido?money(x.recibido):"—"}</td>
      <td class="n" style="color:${disp<0?"var(--red2)":"var(--text)"};font-weight:700">${money(disp)}</td></tr>`;
  }).join("");
  return `<div style="display:flex;gap:10px;margin-bottom:12px;flex-wrap:wrap;font-size:12px;color:var(--text2)">
      <span>Pedidos por aprobar: <b style="color:var(--text)">${r.pedidos_pendientes}</b></span> ·
      <span>Pedidos aprobados sin OC: <b style="color:var(--text)">${r.pedidos_sin_oc}</b></span> ·
      <span>OC por aprobar: <b style="color:var(--text)">${r.ordenes_por_aprobar}</b></span> ·
      <span>OC por aprobar financiero: <b style="color:var(--text)">${r.ordenes_por_aprobar_fin}</b></span></div>
    <style>#cmp-res td.n,#cmp-res th.n{text-align:right;font-family:var(--mono);white-space:nowrap;padding:6px 4px}</style>
    <div style="overflow-x:auto"><table id="cmp-res" style="width:100%;font-size:12px;border-collapse:collapse">
      <tr style="color:var(--text3);font-size:10px;text-transform:uppercase;letter-spacing:1px"><th style="text-align:left">Cód</th><th style="text-align:left">Partida</th>
      <th class="n">Presupuesto</th><th class="n">Gastado</th><th class="n">OC por aprobar</th><th class="n">OC por recibir</th><th class="n">OC recibidas</th><th class="n">Disponible</th></tr>
      ${filas}</table></div>
    <div style="font-size:11px;color:var(--text3);margin-top:10px">Disponible = presupuesto − gastado − órdenes aprobadas aún no recibidas. Las OC recibidas no cuentan como gasto hasta que se registre el gasto con su factura.</div>`;
}

// ── Proveedores ─────────────────────────────────────────────────
function renderProveedores(){
  const form = caja("Agregar proveedor", `
    <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px">
      <div>${lbl("NOMBRE *")}<input id="prov-nombre" class="input-obra"></div>
      <div>${lbl("CÉDULA")}<input id="prov-cedula" class="input-obra"></div>
      <div>${lbl("CONTACTO")}<input id="prov-contacto" class="input-obra"></div>
      <div>${lbl("TELÉFONO")}<input id="prov-telefono" class="input-obra"></div>
      <div>${lbl("EMAIL")}<input id="prov-email" class="input-obra"></div>
      <div>${lbl("NOTAS")}<input id="prov-notas" class="input-obra" placeholder="Ej: entrega martes y jueves"></div>
    </div>
    <div style="display:flex;justify-content:flex-end;margin-top:10px"><button class="btn-obra-primary" onclick="Compras.guardarProveedor()">+ Agregar</button></div>`);
  if(!C.proveedores.length) return form + `<div style="text-align:center;padding:24px;color:var(--text3)">Sin proveedores</div>`;
  return form + `<table style="width:100%;font-size:12px;border-collapse:collapse">
    <tr style="color:var(--text3);font-size:10px;text-transform:uppercase;letter-spacing:1px;text-align:left"><th>Nombre</th><th>Cédula</th><th>Contacto</th><th>Teléfono</th><th>Email</th><th></th></tr>
    ${C.proveedores.map(p=>`<tr style="border-top:1px solid var(--border);${p.activo?"":"opacity:0.45"}">
      <td style="padding:6px 4px;color:var(--text)">${esc(p.nombre)}${p.notas?`<div style="font-size:10px;color:var(--text3)">${esc(p.notas)}</div>`:""}</td>
      <td style="color:var(--text2)">${esc(p.cedula)}</td><td style="color:var(--text2)">${esc(p.contacto)}</td>
      <td style="color:var(--text2)">${esc(p.telefono)}</td><td style="color:var(--text2)">${esc(p.email)}</td>
      <td style="text-align:right"><button class="btn-obra" onclick="Compras.toggleProveedor(${p.id})">${p.activo?"Desactivar":"Activar"}</button></td></tr>`).join("")}
  </table>`;
}

async function guardarProveedor(){
  const v = id => document.getElementById(id).value.trim();
  const body = {nombre:v("prov-nombre"), cedula:v("prov-cedula"), contacto:v("prov-contacto"),
                telefono:v("prov-telefono"), email:v("prov-email"), notas:v("prov-notas")};
  if(!body.nombre) return alert("El nombre es obligatorio.");
  try { await api("/api/compras/proveedores", {body}); C.proveedores = await api("/api/compras/proveedores?todos=1"); renderTab(); }
  catch(e){ alert("Error: " + e.message); }
}
async function toggleProveedor(id){
  const p = C.proveedores.find(x => x.id === id); if(!p) return;
  try { await api(`/api/compras/proveedores/${id}`, {method:"PUT", body:{...p, activo:!p.activo}});
        C.proveedores = await api("/api/compras/proveedores?todos=1"); renderTab(); }
  catch(e){ alert("Error: " + e.message); }
}

window.Compras = {abrir:abrirModalCompras, agregarFila, guardarPedido, revisarPedido, cancelarPedido, nuevaOCdesdePedido,
  recalcularOC, guardarOC, revisarOC, recibirOC, anularOC, guardarProveedor, toggleProveedor};
window.abrirModalCompras = abrirModalCompras;
})();
