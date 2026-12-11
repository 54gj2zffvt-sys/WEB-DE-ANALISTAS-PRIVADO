/* Smart-Ventas (sin servidor) — todo corre en el navegador.
   Nada de esto se sube a ningun servidor: el Excel se lee localmente con
   SheetJS, los calculos se hacen aqui mismo, y lo unico que se "guarda" es en
   IndexedDB de TU navegador (para no tener que volver a subir el archivo cada
   vez) -- nunca sale de tu equipo. */

const COLUMN_ALIASES = {
  fecha: ["fecha", "date", "fechaventa", "dia", "diadeventa"],
  cliente: ["nombrecliente", "razonsocial", "cliente", "customer", "comprador"],
  producto: ["nomart", "nombrearticulo", "producto", "product", "descripcion", "articulo", "item"],
  cantidad: ["cantidad", "qty", "quantity", "unidades", "cant"],
  monto: ["monto", "total", "importe", "venta", "montototal", "preciototal", "subtotal", "valor"],
};
const OPTIONAL_ALIASES = {
  bodega: ["bodega", "almacen", "sucursal"],
  categoria: ["nomgrupo", "grupo", "categoria", "familia", "rubro"],
  equivalencia: ["equivalencia", "factorequivalencia", "factor"],
  vendedor: ["nombrevendedor", "vendedor", "asesor", "ejecutivo"],
  numfact: ["numfact", "numfac", "numerofactura", "nrofactura", "numfactura", "factura", "nfactura"],
  finca: ["hacienda", "finca", "predio"],
};
const ALL_ALIASES = [
  ...Object.values(COLUMN_ALIASES).flat(),
  ...Object.values(OPTIONAL_ALIASES).flat(),
];
const PRESUPUESTO_ALIASES = {
  mes: ["mes", "periodo", "month"],
  anio: ["anio", "ano", "año", "year"],
  presupuesto: ["presupuesto", "meta", "budget", "objetivo"],
};
const MESES_NOMBRE = [
  "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
  "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
];
const MESES_ABREV = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];
const MESES_ES = {
  enero: 1, febrero: 2, marzo: 3, abril: 4, mayo: 5, junio: 6,
  julio: 7, agosto: 8, septiembre: 9, setiembre: 9, octubre: 10,
  noviembre: 11, diciembre: 12,
};
const TAMANO_PRODUCTO_RE = /\s*\d+([.,]\d+)?\s*(litros?|lt\.?|l\.?|kilos?|kg\.?|gramos?|gr\.?|ml|cc)\.?\s*$/i;

function normalize(s) {
  if (s === null || s === undefined) return "";
  let out = String(s).trim().toLowerCase();
  out = out.normalize("NFKD").replace(/[̀-ͯ]/g, "");
  out = out.replace(/_/g, " ").replace(/-/g, " ");
  out = out.replace(/\s+/g, "");
  return out;
}

function limpiarNombreProducto(nombre) {
  const s = String(nombre || "").trim();
  const limpio = s.replace(TAMANO_PRODUCTO_RE, "").trim();
  return limpio || s;
}

function nombreMes(anioMes) {
  if (!anioMes) return "";
  const [anio, mes] = anioMes.split("-");
  const idx = parseInt(mes, 10) - 1;
  if (idx < 0 || idx > 11) return anioMes;
  return `${MESES_ABREV[idx]}-${anio.slice(-2)}`;
}

function mapColumns(columns, aliasesDef) {
  const normCols = {};
  columns.forEach((c) => { normCols[normalize(c)] = c; });
  const mapping = {};
  Object.entries(aliasesDef).forEach(([target, aliases]) => {
    let found = null;
    for (const alias of aliases) {
      if (normCols[alias] !== undefined) { found = normCols[alias]; break; }
    }
    if (!found) {
      for (const [normC, origC] of Object.entries(normCols)) {
        if (aliases.some((a) => normC.includes(a))) { found = origC; break; }
      }
    }
    mapping[target] = found;
  });
  return mapping;
}

function findHeaderRow(rows, aliasList) {
  const maxScan = Math.min(rows.length, 15);
  let bestRow = 0, bestScore = 0;
  for (let i = 0; i < maxScan; i++) {
    const celdas = (rows[i] || []).filter((v) => v !== null && v !== undefined && v !== "").map(normalize);
    let score = 0;
    celdas.forEach((c) => {
      if (aliasList.some((alias) => alias === c || (alias.length > 3 && c.includes(alias)))) score++;
    });
    if (score > bestScore) { bestScore = score; bestRow = i; }
  }
  return bestScore >= 2 ? bestRow : 0;
}

function parseFecha(valor) {
  if (valor instanceof Date && !isNaN(valor)) return valor;
  if (typeof valor === "number") {
    // Numero de serie de Excel
    const utc = XLSX.SSF.parse_date_code(valor);
    if (utc) return new Date(Date.UTC(utc.y, utc.m - 1, utc.d));
  }
  const s = String(valor || "").trim();
  if (!s) return null;
  // "2025.02.21" / "2025-02-21" / "2025/02/21"
  let m = s.match(/^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  // "21/02/2025" / "21-02-2025" (dia primero)
  m = s.match(/^(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})/);
  if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
  // "Enero 2025" + columna Año aparte se maneja fuera de esta funcion
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

function anioMesDe(fecha) {
  const y = fecha.getUTCFullYear();
  const m = String(fecha.getUTCMonth() + 1).padStart(2, "0");
  return `${y}-${m}`;
}

async function leerExcelComoFilas(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
  return raw;
}

function filasAObjetos(raw, headerRowIdx) {
  const headers = (raw[headerRowIdx] || []).map((h) => (h === null || h === undefined ? "" : String(h)));
  const out = [];
  for (let i = headerRowIdx + 1; i < raw.length; i++) {
    const fila = raw[i];
    if (!fila) continue;
    const obj = {};
    headers.forEach((h, idx) => { if (h) obj[h] = fila[idx]; });
    out.push(obj);
  }
  return out;
}

function parseVentasWorkbook(raw) {
  const headerRowIdx = findHeaderRow(raw, ALL_ALIASES);
  const filas = filasAObjetos(raw, headerRowIdx);
  if (!filas.length) return { filas: [], faltantes: Object.keys(COLUMN_ALIASES), columnasDetectadas: raw[headerRowIdx] || [] };
  const columnas = Object.keys(filas[0]);
  const mapping = mapColumns(columnas, { ...COLUMN_ALIASES, ...OPTIONAL_ALIASES });
  const faltantes = Object.keys(COLUMN_ALIASES).filter((k) => !mapping[k]);
  if (faltantes.length) return { filas: [], faltantes, columnasDetectadas: columnas };

  const procesadas = [];
  for (const f of filas) {
    const fecha = parseFecha(f[mapping.fecha]);
    const monto = parseFloat(f[mapping.monto]);
    const cantidad = parseFloat(f[mapping.cantidad]);
    if (!fecha || isNaN(monto)) continue;
    const producto = String(f[mapping.producto] ?? "").trim();
    const cliente = String(f[mapping.cliente] ?? "").trim();
    if (!producto || !cliente) continue;
    const equivalencia = mapping.equivalencia ? parseFloat(f[mapping.equivalencia]) : NaN;
    const litros = !isNaN(equivalencia) && !isNaN(cantidad) ? cantidad * equivalencia : 0;
    procesadas.push({
      fecha: fecha.toISOString().slice(0, 10),
      anio_mes: anioMesDe(fecha),
      anio: String(fecha.getUTCFullYear()),
      cliente,
      producto,
      producto_limpio: limpiarNombreProducto(producto),
      cantidad: isNaN(cantidad) ? 0 : cantidad,
      monto,
      bodega: mapping.bodega ? String(f[mapping.bodega] ?? "").trim() : "",
      categoria: mapping.categoria ? String(f[mapping.categoria] ?? "").trim() : "",
      vendedor: mapping.vendedor ? String(f[mapping.vendedor] ?? "").trim() : "",
      numfact: mapping.numfact ? String(f[mapping.numfact] ?? "").replace(/\.0$/, "").trim() : "",
      finca: mapping.finca ? String(f[mapping.finca] ?? "").trim() : "",
      cantidad_litros: litros,
    });
  }
  return { filas: procesadas, faltantes: [], columnasDetectadas: columnas };
}

function parsePresupuestoWorkbook(raw) {
  const headerRowIdx = findHeaderRow(raw, [...PRESUPUESTO_ALIASES.mes, ...PRESUPUESTO_ALIASES.anio, ...PRESUPUESTO_ALIASES.presupuesto]);
  const filas = filasAObjetos(raw, headerRowIdx);
  if (!filas.length) return { filas: [] };
  const columnas = Object.keys(filas[0]);
  const mapping = mapColumns(columnas, PRESUPUESTO_ALIASES);
  if (!mapping.mes || !mapping.presupuesto) return { filas: [] };

  const out = [];
  for (const f of filas) {
    const presupuesto = parseFloat(f[mapping.presupuesto]);
    if (isNaN(presupuesto)) continue;
    let anioMes = null;
    const mesRaw = String(f[mapping.mes] ?? "").trim();
    let m = mesRaw.match(/^(\d{4})[-/](\d{1,2})$/);
    if (m) {
      anioMes = `${m[1]}-${String(+m[2]).padStart(2, "0")}`;
    } else {
      const mesNombre = normalize(mesRaw.replace(/[0-9]/g, ""));
      const mesNum = MESES_ES[mesNombre];
      const anioCol = mapping.anio ? String(f[mapping.anio] ?? "").trim() : "";
      const anioMatch = (mesRaw.match(/\d{4}/) || [])[0] || anioCol;
      if (mesNum && anioMatch) anioMes = `${anioMatch}-${String(mesNum).padStart(2, "0")}`;
    }
    if (anioMes) out.push({ anio_mes: anioMes, presupuesto });
  }
  return { filas: out };
}

/* ---------- IndexedDB (todo queda SOLO en este navegador) ---------- */
const DB_NAME = "smart-ventas-local";
const DB_VERSION = 1;
function abrirDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains("ventas")) db.createObjectStore("ventas", { keyPath: "id" });
      if (!db.objectStoreNames.contains("presupuesto")) db.createObjectStore("presupuesto", { keyPath: "anio_mes" });
      if (!db.objectStoreNames.contains("lotes")) db.createObjectStore("lotes", { keyPath: "id", autoIncrement: true });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
function txStore(db, storeName, mode) {
  return db.transaction(storeName, mode).objectStore(storeName);
}
function idOf(f) {
  return [f.fecha, f.cliente, f.producto, f.monto, f.numfact, f.cantidad].join("|");
}
async function guardarVentas(filas) {
  const db = await abrirDB();
  return new Promise((resolve, reject) => {
    const store = txStore(db, "ventas", "readwrite");
    let nuevas = 0;
    filas.forEach((f) => {
      const reg = { ...f, id: idOf(f) };
      const req = store.add(reg);
      req.onsuccess = () => { nuevas++; };
      req.onerror = (e) => { e.preventDefault(); }; // ya existia (duplicado), se ignora
    });
    const tx = store.transaction;
    tx.oncomplete = () => resolve(nuevas);
    tx.onerror = () => reject(tx.error);
  });
}
async function guardarPresupuesto(filas) {
  const db = await abrirDB();
  return new Promise((resolve, reject) => {
    const store = txStore(db, "presupuesto", "readwrite");
    filas.forEach((f) => store.put(f));
    const tx = store.transaction;
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}
async function guardarLote(info) {
  const db = await abrirDB();
  return new Promise((resolve, reject) => {
    const store = txStore(db, "lotes", "readwrite");
    store.add(info);
    const tx = store.transaction;
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}
async function leerTodo(storeName) {
  const db = await abrirDB();
  return new Promise((resolve, reject) => {
    const store = txStore(db, storeName, "readonly");
    const req = store.getAll();
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function borrarTodo() {
  const db = await abrirDB();
  await Promise.all(["ventas", "presupuesto", "lotes"].map((name) => new Promise((resolve, reject) => {
    const store = txStore(db, name, "readwrite");
    const req = store.clear();
    req.onsuccess = resolve;
    req.onerror = () => reject(req.error);
  })));
}

/* ---------- Construccion del dashboard (igual de espiritu que la version con servidor) ---------- */
function construirDashboard(ventas, presupuestos, mesSel) {
  if (!ventas.length) return null;
  const mesesOrdenados = [...new Set(ventas.map((v) => v.anio_mes))].sort();
  const presupuestosMap = {};
  presupuestos.forEach((p) => { presupuestosMap[p.anio_mes] = p.presupuesto; });

  let esAnual = false, anioSel = null, mesActual;
  if (mesSel && /^A\d{4}$/.test(mesSel) && mesesOrdenados.some((m) => m.startsWith(mesSel.slice(1)))) {
    esAnual = true;
    anioSel = mesSel.slice(1);
    mesActual = [...mesesOrdenados].filter((m) => m.startsWith(anioSel)).sort().pop();
  } else {
    mesActual = mesesOrdenados.includes(mesSel) ? mesSel : mesesOrdenados[mesesOrdenados.length - 1];
  }
  const idxActual = mesesOrdenados.indexOf(mesActual);
  const mesAnterior = idxActual > 0 ? mesesOrdenados[idxActual - 1] : null;
  const anioActual = mesActual.slice(0, 4);

  const dfActual = esAnual ? ventas.filter((v) => v.anio_mes.startsWith(anioSel)) : ventas.filter((v) => v.anio_mes === mesActual);
  const dfAnterior = esAnual
    ? ventas.filter((v) => v.anio_mes.startsWith(String(+anioSel - 1)))
    : (mesAnterior ? ventas.filter((v) => v.anio_mes === mesAnterior) : []);
  const dfHistorico = esAnual
    ? ventas.filter((v) => !v.anio_mes.startsWith(anioSel))
    : ventas.filter((v) => v.anio_mes !== mesActual);
  const dfAnio = ventas.filter((v) => v.anio_mes.startsWith(anioActual) && v.anio_mes <= mesActual);

  const sum = (arr, f) => arr.reduce((a, b) => a + f(b), 0);
  const totalMes = sum(dfActual, (v) => v.monto);
  const totalAnterior = sum(dfAnterior, (v) => v.monto);
  const crecimiento = totalAnterior ? ((totalMes - totalAnterior) / totalAnterior) * 100 : null;
  const clientesActivos = new Set(dfActual.map((v) => v.cliente)).size;
  const productosVendidos = new Set(dfActual.map((v) => v.producto_limpio)).size;
  const totalAnioActual = sum(dfAnio, (v) => v.monto);

  const hayLitros = sum(dfActual, (v) => v.cantidad_litros) > 0;

  function agrupar(arr, keyFn) {
    const m = new Map();
    arr.forEach((v) => {
      const k = keyFn(v);
      if (!m.has(k)) m.set(k, { monto: 0, cantidad: 0, litros: 0, clientes: new Set(), facturas: new Set() });
      const g = m.get(k);
      g.monto += v.monto; g.cantidad += v.cantidad; g.litros += v.cantidad_litros;
      g.clientes.add(v.cliente);
      if (v.numfact) g.facturas.add(v.numfact);
    });
    return m;
  }

  const porProducto = agrupar(dfActual, (v) => v.producto_limpio);
  const topProductos = [...porProducto.entries()]
    .map(([producto, g]) => ({ producto, monto: g.monto, cantidad: g.cantidad, litros: g.litros }))
    .sort((a, b) => b.monto - a.monto).slice(0, 10)
    .map((p) => ({ ...p, precio_promedio_litro: p.litros > 0 ? p.monto / p.litros : null }));

  const porCliente = agrupar(dfActual, (v) => v.cliente);
  const topClientes = [...porCliente.entries()]
    .map(([cliente, g]) => ({ cliente, monto: g.monto, facturas: g.facturas.size || g.clientes.size }))
    .sort((a, b) => b.monto - a.monto).slice(0, 10);

  const resumenMensual = mesesOrdenados
    .filter((m) => m.startsWith(anioActual))
    .map((m) => {
      const dm = ventas.filter((v) => v.anio_mes === m);
      const acumulado = sum(ventas.filter((v) => v.anio_mes.startsWith(anioActual) && v.anio_mes <= m), (v) => v.monto);
      const presupuesto = presupuestosMap[m] || null;
      const monto = sum(dm, (v) => v.monto);
      return {
        anio_mes: m,
        mes_nombre: nombreMes(m),
        monto,
        acumulado,
        presupuesto,
        cumplimiento_pct: presupuesto ? (monto / presupuesto) * 100 : null,
        clientes: new Set(dm.map((v) => v.cliente)).size,
        litros: sum(dm, (v) => v.cantidad_litros),
      };
    });

  // Clientes nuevos / inactivos (version simple: todo el historico cargado)
  const clientesMesActual = new Set(dfActual.map((v) => v.cliente));
  const clientesHistoricos = new Set(dfHistorico.map((v) => v.cliente));
  const clientesNuevos = [...clientesMesActual].filter((c) => !clientesHistoricos.has(c));
  const dfComparacionInactivos = esAnual
    ? ventas.filter((v) => v.anio_mes.startsWith(String(+anioSel - 1)))
    : ventas.filter((v) => v.anio_mes.startsWith(anioActual) && v.anio_mes !== mesActual);
  const clientesComparacion = new Set(dfComparacionInactivos.map((v) => v.cliente));
  const clientesInactivos = [...clientesComparacion].filter((c) => !clientesMesActual.has(c))
    .map((c) => ({ cliente: c, monto_historico: sum(dfComparacionInactivos.filter((v) => v.cliente === c), (v) => v.monto) }))
    .sort((a, b) => b.monto_historico - a.monto_historico)
    .slice(0, 15);

  // Insights
  const insights = [];
  if (crecimiento !== null) {
    insights.push(`Las ventas de ${esAnual ? "Año " + anioSel : nombreMes(mesActual)} ${crecimiento >= 0 ? "subieron" : "bajaron"} ${Math.abs(crecimiento).toFixed(1)}% respecto al ${esAnual ? "mismo período del año anterior" : "mes anterior"}.`);
  }
  const top3ProdMonto = topProductos.slice(0, 3).reduce((a, p) => a + p.monto, 0);
  const concentracionProd = totalMes ? (top3ProdMonto / totalMes) * 100 : 0;
  if (concentracionProd >= 50 && topProductos.length) {
    insights.push(`Alta concentración: el ${concentracionProd.toFixed(0)}% de las ventas depende de solo ${Math.min(3, topProductos.length)} productos (${topProductos.slice(0, 3).map((p) => p.producto).join(", ")}).`);
  }
  const top5CliMonto = topClientes.slice(0, 5).reduce((a, c) => a + c.monto, 0);
  const concentracionCli = totalMes ? (top5CliMonto / totalMes) * 100 : 0;
  if (concentracionCli >= 50 && topClientes.length) {
    insights.push(`Dependencia de pocos clientes: el ${concentracionCli.toFixed(0)}% de las ventas viene de tus ${Math.min(5, topClientes.length)} clientes principales (encabezados por ${topClientes.slice(0, 2).map((c) => c.cliente).join(", ")}).`);
  }
  if (clientesNuevos.length) {
    insights.push(`Llegaron ${clientesNuevos.length} clientes nuevos: ${clientesNuevos.slice(0, 5).join(", ")}${clientesNuevos.length > 5 ? " y " + (clientesNuevos.length - 5) + " más" : ""}.`);
  }
  if (clientesInactivos.length) {
    insights.push(`${clientesInactivos.length} clientes que compraban antes no compraron esta vez, entre ellos ${clientesInactivos.slice(0, 3).map((c) => c.cliente).join(", ")}.`);
  }
  if (resumenMensual.length > 1) {
    const mejor = [...resumenMensual].sort((a, b) => b.monto - a.monto)[0];
    const peor = [...resumenMensual].sort((a, b) => a.monto - b.monto)[0];
    insights.push(`En lo que va del histórico cargado, el mejor mes fue ${mejor.mes_nombre} ($${mejor.monto.toLocaleString("es-EC", { maximumFractionDigits: 0 })}) y el más flojo ${peor.mes_nombre} ($${peor.monto.toLocaleString("es-EC", { maximumFractionDigits: 0 })}).`);
  }

  const presupuestoMesActual = esAnual ? null : (presupuestosMap[mesActual] || null);
  const cumplimientoMesActual = presupuestoMesActual ? (totalMes / presupuestoMesActual) * 100 : null;
  const presupuestoAnioActual = sum(Object.entries(presupuestosMap).filter(([am]) => am.startsWith(anioActual) && am <= mesActual), ([, v]) => v) || null;
  const cumplimientoAnioActual = presupuestoAnioActual ? (totalAnioActual / presupuestoAnioActual) * 100 : null;
  const presupuestoAnioCompleto = sum(Object.entries(presupuestosMap).filter(([am]) => am.startsWith(anioActual)), ([, v]) => v) || null;
  const cumplimientoAnioCompleto = presupuestoAnioCompleto ? (totalAnioActual / presupuestoAnioCompleto) * 100 : null;
  const diferenciaAnioCompleto = presupuestoAnioCompleto ? totalAnioActual - presupuestoAnioCompleto : null;

  return {
    esAnual, anioSel, mesActual, anioActual, mesesOrdenados, hayLitros,
    totalMes, crecimiento, clientesActivos, productosVendidos, totalAnioActual,
    topProductos, topClientes, resumenMensual, insights,
    clientesNuevos, clientesInactivos,
    presupuestoMesActual, cumplimientoMesActual,
    presupuestoAnioActual, cumplimientoAnioActual,
    presupuestoAnioCompleto, cumplimientoAnioCompleto, diferenciaAnioCompleto,
  };
}

/* ---------- Render ---------- */
const fmt$ = (n) => "$" + Number(n || 0).toLocaleString("es-EC", { maximumFractionDigits: 0 });
const fmtN = (n) => Number(n || 0).toLocaleString("es-EC", { maximumFractionDigits: 0 });
const fmtPct = (n, signo) => (n === null || n === undefined ? "—" : (signo ? (n >= 0 ? "+" : "") : "") + n.toFixed(1) + "%");

let chartMensual = null;
let estadoActual = { ventas: [], presupuestos: [], mesSel: null };

function el(tag, attrs = {}, children = []) {
  const e = document.createElement(tag);
  Object.entries(attrs).forEach(([k, v]) => {
    if (k === "class") e.className = v;
    else if (k === "html") e.innerHTML = v;
    else e.setAttribute(k, v);
  });
  (Array.isArray(children) ? children : [children]).forEach((c) => {
    if (c === null || c === undefined) return;
    e.appendChild(typeof c === "string" ? document.createTextNode(c) : c);
  });
  return e;
}

function mostrarFlash(msg, tipo) {
  const area = document.getElementById("flashArea");
  const div = el("div", { class: `flash ${tipo}` }, msg);
  area.innerHTML = "";
  area.appendChild(div);
  setTimeout(() => { if (area.contains(div)) area.removeChild(div); }, 6000);
}

async function refrescarSelectorMeses(data) {
  const sel = document.getElementById("selectorMes");
  sel.innerHTML = "";
  const anios = [...new Set(data.mesesOrdenados.map((m) => m.slice(0, 4)))].sort().reverse();
  anios.forEach((a) => {
    const opt = el("option", { value: `A${a}` }, `Año ${a} completo`);
    if (data.esAnual && data.anioSel === a) opt.selected = true;
    sel.appendChild(opt);
  });
  [...data.mesesOrdenados].sort().reverse().forEach((m) => {
    const opt = el("option", { value: m }, nombreMes(m));
    if (!data.esAnual && data.mesActual === m) opt.selected = true;
    sel.appendChild(opt);
  });
}

function renderDashboard(data) {
  document.getElementById("empty").style.display = "none";
  const dash = document.getElementById("dashboard");
  dash.style.display = "block";
  refrescarSelectorMeses(data);

  const periodoLabel = data.esAnual ? `Año ${data.anioSel}` : nombreMes(data.mesActual);
  document.getElementById("tituloMensual").textContent = `Ventas mes a mes — ${data.anioActual}`;
  document.getElementById("tituloProductos").textContent = `Top productos de ${periodoLabel}`;
  document.getElementById("tituloClientes").textContent = `Top clientes de ${periodoLabel}`;
  document.getElementById("tituloInactivos").textContent = `Clientes que no compraron en ${periodoLabel}`;
  document.getElementById("tituloNuevos").textContent = `Clientes nuevos en ${periodoLabel}`;

  // Hero
  document.getElementById("heroLabel").textContent = data.esAnual ? "Ventas del año" : "Ventas del mes";
  document.getElementById("heroValue").textContent = fmt$(data.totalMes);
  const heroBadge = document.getElementById("heroBadge");
  if (data.crecimiento === null) {
    heroBadge.textContent = "Sin período anterior para comparar";
    heroBadge.className = "badge-cmp";
  } else {
    heroBadge.textContent = `${fmtPct(data.crecimiento, true)} vs. ${data.esAnual ? "mismo período del año anterior" : "mes anterior"}`;
    heroBadge.className = `badge-cmp ${data.crecimiento >= 0 ? "up" : "down"}`;
  }
  const cumpHero = data.esAnual ? data.cumplimientoAnioActual : data.cumplimientoMesActual;
  const presHero = data.esAnual ? data.presupuestoAnioActual : data.presupuestoMesActual;
  const heroPresu = document.getElementById("heroPresupuesto");
  if (presHero) {
    const dif = (data.esAnual ? data.totalAnioActual : data.totalMes) - presHero;
    heroPresu.style.display = "";
    heroPresu.textContent = `${cumpHero.toFixed(0)}% del presupuesto (${dif >= 0 ? "+" : ""}${fmtN(dif)})`;
    heroPresu.className = `badge-cmp ${dif <= 0 ? "up" : "down"}`;
  } else {
    heroPresu.style.display = "none";
  }

  // KPIs secundarios
  document.getElementById("kpiClientes").textContent = data.clientesActivos;
  document.getElementById("kpiProductos").textContent = data.productosVendidos;
  document.getElementById("kpiVentasAnio").textContent = fmt$(data.totalAnioActual);
  document.getElementById("kpiVentasAnioLabel").textContent = `Ventas totales ${data.anioActual}`;

  const kpiPresuAnio = document.getElementById("kpiPresupuestoAnioWrap");
  if (data.presupuestoAnioCompleto) {
    kpiPresuAnio.style.display = "";
    document.getElementById("kpiPresupuestoAnio").textContent = data.cumplimientoAnioCompleto.toFixed(0) + "%";
    document.getElementById("kpiPresupuestoAnio").className = "value" + (data.cumplimientoAnioCompleto >= 100 ? " up" : "");
    const dif = data.diferenciaAnioCompleto;
    document.getElementById("kpiDiferencia").textContent = (dif >= 0 ? "+" : "-") + fmt$(Math.abs(dif));
    document.getElementById("kpiDiferencia").style.color = dif < 0 ? "var(--danger)" : "var(--accent2)";
  } else {
    kpiPresuAnio.style.display = "none";
  }

  // Insights
  const ins = document.getElementById("insightsList");
  ins.innerHTML = "";
  data.insights.forEach((i) => ins.appendChild(el("li", {}, i)));
  if (!data.insights.length) ins.appendChild(el("li", {}, "Sin observaciones particulares para este período."));

  // Tabla mensual
  const headMes = document.getElementById("tablaMensualHead");
  headMes.innerHTML = `<tr><th>Mes</th><th class="num">Presupuesto</th><th class="num">Monto</th><th class="num">Acumulado año</th><th class="num">% Presupuesto</th>${data.hayLitros ? '<th class="num">Litros</th>' : ""}<th class="num">Clientes</th></tr>`;
  const bodyMes = document.getElementById("tablaMensualBody");
  bodyMes.innerHTML = "";
  data.resumenMensual.forEach((m) => {
    const tr = el("tr", {}, [
      el("td", {}, m.mes_nombre),
      el("td", { class: "num" }, m.presupuesto ? fmt$(m.presupuesto) : "—"),
      el("td", { class: "num" }, fmt$(m.monto)),
      el("td", { class: "num" }, fmt$(m.acumulado)),
      el("td", { class: "num" }, m.cumplimiento_pct ? m.cumplimiento_pct.toFixed(0) + "%" : "—"),
      ...(data.hayLitros ? [el("td", { class: "num" }, fmtN(m.litros))] : []),
      el("td", { class: "num" }, String(m.clientes)),
    ]);
    bodyMes.appendChild(tr);
  });

  // Chart mensual
  const ctx = document.getElementById("chartMensual");
  const montos = data.resumenMensual.map((m) => m.monto);
  const minM = Math.min(...montos), maxM = Math.max(...montos);
  const piso = Math.max(0, minM - (maxM - minM) * 0.6);
  if (chartMensual) chartMensual.destroy();
  chartMensual = new Chart(ctx, {
    type: "line",
    data: {
      labels: data.resumenMensual.map((m) => m.mes_nombre),
      datasets: [{ label: "Ventas", data: montos, borderColor: "#2f9ef0", backgroundColor: "rgba(47,158,240,0.15)", fill: true, tension: 0.35 }],
    },
    options: {
      plugins: { legend: { display: false } },
      scales: {
        x: { ticks: { color: "#9297aa" }, grid: { color: "rgba(255,255,255,0.08)" } },
        y: { suggestedMin: piso, ticks: { color: "#9297aa" }, grid: { color: "rgba(255,255,255,0.08)" } },
      },
    },
  });

  // Top productos
  const bodyProd = document.getElementById("tablaProductosBody");
  bodyProd.innerHTML = "";
  document.getElementById("tablaProductosHead").innerHTML = `<tr><th>Producto</th>${data.hayLitros ? '<th class="num">Litros</th>' : ""}<th class="num">Monto</th>${data.hayLitros ? '<th class="num">Precio promedio por litro</th>' : ""}</tr>`;
  data.topProductos.forEach((p) => {
    bodyProd.appendChild(el("tr", {}, [
      el("td", {}, p.producto),
      ...(data.hayLitros ? [el("td", { class: "num" }, fmtN(p.litros))] : []),
      el("td", { class: "num" }, fmt$(p.monto)),
      ...(data.hayLitros ? [el("td", { class: "num" }, p.precio_promedio_litro !== null ? "$" + p.precio_promedio_litro.toFixed(2) : "—")] : []),
    ]));
  });

  // Top clientes
  const bodyCli = document.getElementById("tablaClientesBody");
  bodyCli.innerHTML = "";
  data.topClientes.forEach((c) => {
    bodyCli.appendChild(el("tr", {}, [el("td", {}, c.cliente), el("td", { class: "num" }, String(c.facturas)), el("td", { class: "num" }, fmt$(c.monto))]));
  });

  // Clientes inactivos / nuevos
  const cardInactivos = document.getElementById("cardInactivos");
  const bodyInactivos = document.getElementById("tablaInactivosBody");
  bodyInactivos.innerHTML = "";
  if (data.clientesInactivos.length) {
    data.clientesInactivos.forEach((c) => bodyInactivos.appendChild(el("tr", {}, [el("td", {}, c.cliente), el("td", { class: "num" }, fmt$(c.monto_historico))])));
    document.getElementById("inactivosVacio").style.display = "none";
    document.getElementById("tablaInactivos").style.display = "";
  } else {
    document.getElementById("inactivosVacio").style.display = "";
    document.getElementById("tablaInactivos").style.display = "none";
  }

  const cardNuevos = document.getElementById("cardNuevos");
  if (data.clientesNuevos.length) {
    cardNuevos.style.display = "";
    const p = document.getElementById("nuevosBadges");
    p.innerHTML = "";
    data.clientesNuevos.forEach((c) => p.appendChild(el("span", { class: "badge" }, c)));
  } else {
    cardNuevos.style.display = "none";
  }
}

async function recalcularYRender(mesSel) {
  const ventas = await leerTodo("ventas");
  const presupuestos = await leerTodo("presupuesto");
  estadoActual.ventas = ventas;
  estadoActual.presupuestos = presupuestos;
  if (!ventas.length) {
    document.getElementById("dashboard").style.display = "none";
    document.getElementById("empty").style.display = "";
    return;
  }
  const data = construirDashboard(ventas, presupuestos, mesSel);
  estadoActual.mesSel = mesSel || (data.esAnual ? "A" + data.anioSel : data.mesActual);
  renderDashboard(data);
}

async function refrescarLotes() {
  const lotes = await leerTodo("lotes");
  const ul = document.getElementById("listaLotes");
  ul.innerHTML = "";
  lotes.slice().reverse().forEach((l) => {
    ul.appendChild(el("li", {}, `${l.nombre} — ${l.filas} filas — ${new Date(l.fecha).toLocaleString("es-EC")}`));
  });
}

document.getElementById("formVentas").addEventListener("submit", async (e) => {
  e.preventDefault();
  const input = document.getElementById("inputVentas");
  const file = input.files[0];
  if (!file) return;
  try {
    const raw = await leerExcelComoFilas(file);
    const { filas, faltantes, columnasDetectadas } = parseVentasWorkbook(raw);
    if (faltantes.length) {
      mostrarFlash(`No pude identificar estas columnas: ${faltantes.join(", ")}. Columnas detectadas: ${columnasDetectadas.join(", ")}.`, "error");
      return;
    }
    const nuevas = await guardarVentas(filas);
    await guardarLote({ nombre: file.name, filas: nuevas, fecha: Date.now() });
    mostrarFlash(`Se cargaron ${nuevas} filas nuevas de "${file.name}" (se ignoraron duplicados exactos).`, "ok");
    input.value = "";
    await recalcularYRender(null);
    await refrescarLotes();
  } catch (err) {
    mostrarFlash("No pude leer el Excel: " + err.message, "error");
  }
});

document.getElementById("formPresupuesto").addEventListener("submit", async (e) => {
  e.preventDefault();
  const input = document.getElementById("inputPresupuesto");
  const file = input.files[0];
  if (!file) return;
  try {
    const raw = await leerExcelComoFilas(file);
    const { filas } = parsePresupuestoWorkbook(raw);
    if (!filas.length) {
      mostrarFlash("No pude leer el presupuesto. Revisa que tenga columnas Mes y Presupuesto.", "error");
      return;
    }
    await guardarPresupuesto(filas);
    mostrarFlash(`Presupuesto cargado: ${filas.length} meses.`, "ok");
    input.value = "";
    await recalcularYRender(estadoActual.mesSel);
  } catch (err) {
    mostrarFlash("No pude leer el presupuesto: " + err.message, "error");
  }
});

document.getElementById("selectorMes").addEventListener("change", (e) => {
  recalcularYRender(e.target.value);
});

document.getElementById("btnBorrarTodo").addEventListener("click", async () => {
  if (!confirm("¿Seguro que quieres borrar todos los datos guardados en este navegador? No se puede deshacer.")) return;
  await borrarTodo();
  mostrarFlash("Se borraron todos los datos locales.", "ok");
  await recalcularYRender(null);
  await refrescarLotes();
});

(async function init() {
  await recalcularYRender(null);
  await refrescarLotes();
})();

