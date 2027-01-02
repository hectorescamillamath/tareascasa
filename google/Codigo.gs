/**
 * Casa en Equipo: datos en línea en una hoja de Google.
 * 1. En la hoja, abre Extensiones > Apps Script, borra lo que haya y pega este código.
 * 2. Ejecuta la función "instalar" y autoriza.
 * 3. Implementar > Nueva implementación > Aplicación web
 *    (Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario).
 *
 * Pestaña "Familias": una fila por familia (código, PIN y nombre).
 * Pestañas "Integrantes", "Tareas" y "Compras": una fila por persona, tarea o producto.
 * Se sincronizan en los dos sentidos con la app.
 * Si pegas una versión nueva de este código: Implementar > Administrar implementaciones >
 * Editar > Versión: Nueva versión. Así se conserva la misma dirección.
 * Este archivo no contiene datos personales.
 */
/* Tareas, premios y menú con los que empieza cada familia nueva. Sin niños en una tarea = para todos. */
const CONFIG_INICIAL = {
 "nombre": "",
 "ninos": [],
 "tareas": [
  {
   "id": "cama",
   "nombre": "Tender la cama",
   "icono": "🛏️",
   "momento": "manana",
   "estrellas": 1,
   "ninos": []
  },
  {
   "id": "dientes-m",
   "nombre": "Cepillarse los dientes",
   "icono": "🪥",
   "momento": "manana",
   "estrellas": 1,
   "ninos": []
  },
  {
   "id": "maleta",
   "nombre": "Alistar la maleta",
   "icono": "🎒",
   "momento": "manana",
   "estrellas": 2,
   "ninos": []
  },
  {
   "id": "tareas",
   "nombre": "Hacer las tareas del colegio",
   "icono": "📚",
   "momento": "tarde",
   "estrellas": 3,
   "ninos": []
  },
  {
   "id": "juguetes",
   "nombre": "Recoger los juguetes",
   "icono": "🧸",
   "momento": "tarde",
   "estrellas": 2,
   "ninos": []
  },
  {
   "id": "mesa",
   "nombre": "Poner la mesa",
   "icono": "🍽️",
   "momento": "noche",
   "estrellas": 2,
   "ninos": []
  },
  {
   "id": "pijama",
   "nombre": "Ponerse la pijama",
   "icono": "🌙",
   "momento": "noche",
   "estrellas": 1,
   "ninos": []
  },
  {
   "id": "dientes-n",
   "nombre": "Cepillarse antes de dormir",
   "icono": "🪥",
   "momento": "noche",
   "estrellas": 1,
   "ninos": []
  }
 ],
 "premios": [
  {
   "id": "peli",
   "nombre": "Elegir la película del viernes",
   "icono": "🎬",
   "costo": 15
  },
  {
   "id": "cena",
   "nombre": "Elegir la cena",
   "icono": "🍕",
   "costo": 20
  },
  {
   "id": "juego",
   "nombre": "Noche de juegos de mesa",
   "icono": "🎲",
   "costo": 25
  },
  {
   "id": "parque",
   "nombre": "Salida al parque con papá o mamá",
   "icono": "🛝",
   "costo": 40
  }
 ],
 "mision": {
  "minutos": 10,
  "trabajos": [
   "Recoger la sala",
   "Llevar ropa al cesto",
   "Limpiar la mesa",
   "Ordenar zapatos"
  ]
 },
 "eventos": [
  {
   "fecha": "2027-01-15",
   "titulo": "Cumpleaños de la abuela",
   "icono": "🎂"
  },
  {
   "fecha": "2027-01-25",
   "titulo": "Regreso al colegio",
   "icono": "🏫"
  }
 ],
 "menu": {
  "lunes": "Arroz con pollo",
  "martes": "Arepas con queso",
  "miercoles": "Pasta con verduras",
  "jueves": "Sopa de lentejas",
  "viernes": "Pizza casera",
  "sabado": "Hamburguesas",
  "domingo": "Sancocho"
 }
};

function instalar() {
  const l = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('hoja', l.getId());
  // Solo crea las pestañas que falten: no toca los datos que ya existan.
  const crear = (nombre, titulos, texto) => {
    if (l.getSheetByName(nombre)) return;
    const h = l.insertSheet(nombre);
    if (texto) h.getRange(texto).setNumberFormat('@');
    h.getRange(1, 1, 1, titulos.length).setValues([titulos]);
  };
  crear('Familias', ['Código de familia', 'PIN de papás', 'Nombre de la familia'], 'A:C');
  for (const nombre in TABLAS) crear(nombre, TABLAS[nombre].titulos, 'A:G');
  crear('Historial', ['Fecha', 'Familia', 'Quién', 'Qué pasó']);
  crear('Datos', ['Familia', 'Datos de la app (no editar)'], 'A:Z');
}

function doGet() { return ContentService.createTextOutput('Casa en Equipo: conexión lista.'); }

function doPost(ev) {
  let r;
  try { r = atender_(JSON.parse(ev.postData.contents)); }
  catch (err) { console.error(err); r = { ok: false, error: 'servidor' }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function atender_(p) {
  const cache = CacheService.getScriptCache();
  const fallos = k => Number(cache.get(k) || 0), falla = k => cache.put(k, String(fallos(k) + 1), 600);
  if (fallos('codigo') >= 60) return { ok: false, error: 'espera' };
  const l = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('hoja'));
  const codigo = limpiaCodigo_(p.codigo);
  const familias = l.getSheetByName('Familias').getDataRange().getDisplayValues().slice(1);
  const fila = codigo && familias.find(f => limpiaCodigo_(f[0]) === codigo);
  if (!fila) { falla('codigo'); return { ok: false, error: 'codigo' }; }
  const familia = String(fila[2] || '').trim(), clave = familia.toLowerCase();
  if (!clave || familias.filter(f => String(f[2] || '').trim().toLowerCase() === clave).length > 1)
    throw new Error('En "Familias", cada familia necesita un nombre propio y sin repetir.');
  const kPin = 'pin-' + codigo;
  const pinBien = x => {
    if (fallos(kPin) >= 10) return false;
    const ok = !!fila[1] && String(x || '') === fila[1].trim();
    if (!ok) falla(kPin);
    return ok;
  };
  if (p.accion === 'pin') return pinBien(p.pin) ? { ok: true } : { ok: false, error: fallos(kPin) >= 10 ? 'espera' : 'pin' };

  const ops = Array.isArray(p.ops) ? p.ops.slice(0, 50) : [];
  unaFamilia = familias.filter(f => String(f[2] || '').trim()).length === 1;
  preparar_(l, familia);
  if (!ops.length) return { ok: true, estado: leerDatos_(l, familia).e, rechazadas: 0 };
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const datos = leerDatos_(l, familia), linea = []; let rechazadas = 0;
    const antes = tablasDe_(datos.e);
    ops.forEach(op => {
      if (!op || datos.vistas.indexOf(op.id) >= 0) return; // ya se había recibido
      if (CON_PIN.indexOf(op.k) >= 0 && !pinBien(op.pin)) { rechazadas++; return; }
      delete op.pin;
      const texto = describir_(datos.e, op);
      aplicar(datos.e, op);
      datos.e.config.nombre = familia;
      datos.vistas.push(op.id);
      if (texto) linea.push([new Date(), limpio_(familia)].concat(texto));
    });
    datos.vistas = datos.vistas.slice(-300);
    compactar_(datos.e);
    escribirTablas_(l, familia, antes, tablasDe_(datos.e));
    guardarDatos_(l, clave, datos);
    if (linea.length) {
      const h = l.getSheetByName('Historial');
      if (h) h.getRange(h.getLastRow() + 1, 1, linea.length, 4).setValues(linea);
    }
    return { ok: true, estado: datos.e, rechazadas: rechazadas };
  } finally { SpreadsheetApp.flush(); candado.releaseLock(); }
}

function limpiaCodigo_(s) { return String(s || '').trim().toLowerCase().replace(/[^a-z0-9\-_]/g, ''); } // igual que en la app
function limpio_(s) { return String(s).replace(/^[=+\-@]/, "'$&"); } // evita que un texto se lea como fórmula

/* ===== Integrantes, Tareas y Compras: lo que dicen estas pestañas manda sobre los datos guardados ===== */
/* En todas: la primera columna es la familia, la segunda es obligatoria y la última es el ID interno. */
const COLORES = ['#f97316', '#0ea5e9', '#22c55e', '#a855f7', '#ec4899', '#eab308'];
const MOMENTOS = { manana: 'Mañana', tarde: 'Tarde', noche: 'Noche' };
const TABLAS = {
  Integrantes: {
    titulos: ['Familia', 'Nombre', 'Rol', 'Avatar', 'Color', 'ID interno (no editar)'],
    leer: (f, i) => {
      const adulto = /^(adult|pap|mam|padre|madre)/.test(simple_(f[2]));
      const n = { id: f[5], nombre: f[1], avatar: f[3] || (adulto ? '🧑' : '🐣'), color: /^#[0-9a-f]{6}$/i.test(f[4]) ? f[4] : COLORES[i % COLORES.length] };
      if (adulto) n.rol = 'adulto';
      return n;
    },
    fila: n => [n.nombre, n.rol === 'adulto' ? 'Adulto' : 'Niño/a', n.avatar, n.color]
  },
  Tareas: {
    titulos: ['Familia', 'Tarea', 'Para', 'Momento', 'Estrellas', 'Ícono', 'ID interno (no editar)'],
    leer: (f, i, ninos) => ({ id: f[6], nombre: f[1], icono: f[5] || '⭐', momento: Object.keys(MOMENTOS).find(m => m === simple_(f[3])) || 'tarde', estrellas: Math.min(10, Math.max(1, parseInt(f[4], 10) || 1)), ninos: para_(f[2], ninos) }),
    fila: (t, ninos) => [t.nombre, textoPara_(t.ninos, ninos), MOMENTOS[t.momento] || 'Tarde', Number(t.estrellas) || 1, t.icono]
  },
  Compras: {
    titulos: ['Familia', 'Producto', 'Cantidad', 'Comprado', 'ID interno (no editar)'],
    leer: f => ({ id: f[4], txt: f[1], cant: f[2], ok: /^(s|x|true|verd|1)/.test(simple_(f[3])) }),
    fila: c => [c.txt, c.cant || '', c.ok ? 'Sí' : 'No']
  }
};
let unaFamilia = false; // con una sola familia se puede dejar vacía la columna Familia

function simple_(s) { return String(s || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }
/* "Para": nombres separados por comas, "Niños" (también si queda vacío) o "Todos". */
function para_(texto, ninos) {
  const t = simple_(texto);
  if (!t || /^(los )?nin[oa]s$/.test(t)) return [];
  if (/^(todos|toda la familia)$/.test(t)) return ninos.map(n => n.id);
  const ids = [];
  t.split(/[,;]/).forEach(x => ninos.forEach(n => { if (simple_(n.nombre) === x.trim() && ids.indexOf(n.id) < 0) ids.push(n.id); }));
  return ids.length ? ids : ['sin-asignar']; // un nombre que no existe no debe dejar la tarea para todos
}
function textoPara_(ids, ninos) {
  if (!ids || !ids.length) return 'Niños';
  if (ninos.length && ninos.every(n => ids.indexOf(n.id) >= 0)) return 'Todos';
  return ninos.filter(n => ids.indexOf(n.id) >= 0).map(n => n.nombre).join(', ') || 'Sin asignar';
}
function celda_(x) { return typeof x === 'number' ? x : String(x == null ? '' : x).replace(/^[=+\-@'\s]+/, ''); } // nunca escribe fórmulas

/* Filas de una familia: [{ fila: número en la hoja, v: valores }] */
function filas_(l, nombre, clave) {
  const ancho = TABLAS[nombre].titulos.length;
  return l.getSheetByName(nombre).getDataRange().getDisplayValues()
    .map((f, i) => ({ fila: i + 1, v: Array.from({ length: ancho }, (_, k) => String(f[k] || '').trim()) }))
    .filter(x => x.fila > 1 && x.v[1] && (x.v[0].toLowerCase() === clave || (!x.v[0] && unaFamilia)));
}
function sinId_(filas) {
  const vistos = {};
  return filas.filter(x => {
    const id = x.v[x.v.length - 1], mal = !/^[a-z0-9][\w-]{0,39}$/i.test(id) || id === 'constructor' || vistos['_' + id];
    vistos['_' + id] = true;
    return mal;
  });
}
/* Pone la familia y los ID que falten en las filas escritas a mano y estrena los datos de una familia nueva. */
function preparar_(l, familia) {
  const clave = familia.toLowerCase(), nueva = () => !filaDatos_(l.getSheetByName('Datos'), clave);
  const faltan = () => Object.keys(TABLAS).filter(t => { const f = filas_(l, t, clave); return sinId_(f).length || f.some(x => !x.v[0]); });
  if (!nueva() && !faltan().length) return;
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    faltan().forEach(t => {
      const h = l.getSheetByName(t), filas = filas_(l, t, clave);
      filas.filter(x => !x.v[0]).forEach(x => h.getRange(x.fila, 1).setValue(familia)); // así no se pierden al agregar otra familia
      sinId_(filas).forEach(x => {
        const id = t.charAt(0).toLowerCase() + Utilities.getUuid().slice(0, 8);
        x.v[x.v.length - 1] = id;
        h.getRange(x.fila, x.v.length).setValue(id);
        if (t === 'Integrantes') { const n = TABLAS[t].leer(x.v, filas.indexOf(x)); h.getRange(x.fila, 4, 1, 2).setValues([[n.avatar, n.color]]); }
      });
    });
    if (nueva()) {
      const e = estadoNuevo(); e.config = JSON.parse(JSON.stringify(CONFIG_INICIAL));
      if (!filas_(l, 'Tareas', clave).length) escribirTabla_(l, 'Tareas', familia, [], e.config.tareas, []);
      guardarDatos_(l, clave, { e: e, vistas: [] });
    }
  } finally { SpreadsheetApp.flush(); candado.releaseLock(); }
}
function tablasDe_(e) { return JSON.parse(JSON.stringify({ Integrantes: e.config.ninos, Tareas: e.config.tareas, Compras: e.compras })); }
/* Lleva a la hoja solo lo que cambió desde la app. */
function escribirTablas_(l, familia, antes, ahora) {
  const nombres = x => JSON.stringify(x.Integrantes.map(n => [n.id, n.nombre]));
  const renombrado = nombres(antes) !== nombres(ahora); // "Para" guarda nombres: hay que reescribirlo
  for (const t in TABLAS) escribirTabla_(l, t, familia, antes[t], ahora[t], ahora.Integrantes, renombrado && t === 'Tareas');
}
function escribirTabla_(l, nombre, familia, antes, ahora, ninos, todo) {
  const h = l.getSheetByName(nombre), def = TABLAS[nombre], filas = filas_(l, nombre, familia.toLowerCase());
  const idDe = x => x.v[x.v.length - 1], nuevos = [];
  ahora.forEach(o => {
    const previo = antes.find(y => y.id === o.id), x = filas.find(y => idDe(y) === o.id);
    if (x && previo && !todo && JSON.stringify(previo) === JSON.stringify(o)) return;
    const valores = def.fila(o, ninos).concat(o.id).map(celda_);
    if (!valores[0]) valores[0] = 'Sin nombre';
    if (x) h.getRange(x.fila, 2, 1, valores.length).setValues([valores]); else nuevos.push([familia].concat(valores));
  });
  filas.filter(x => !ahora.some(o => o.id === idDe(x))).reverse().forEach(x => h.deleteRow(x.fila));
  if (nuevos.length) h.getRange(h.getLastRow() + 1, 1, nuevos.length, nuevos[0].length).setValues(nuevos);
}
/* Si se cambia el nombre de una familia o de una persona en la hoja, lo actualiza en las demás pestañas. */
function onEdit(ev) {
  const r = ev && ev.range, viejo = ev && ev.oldValue, nuevo = ev && ev.value;
  if (!r || !viejo || !nuevo || r.getRow() < 2) return;
  const l = r.getSheet().getParent(), hoja = r.getSheet().getName();
  const igual = (a, b) => simple_(a) === simple_(b);
  const cambiar = (nombre, col, f) => {
    const h = l.getSheetByName(nombre), n = h ? h.getLastRow() - 1 : 0; if (n < 1) return;
    h.getRange(2, 1, n, col).getDisplayValues().forEach((v, i) => { const x = f(v); if (x !== null) h.getRange(i + 2, col).setValue(x); });
  };
  if (hoja === 'Familias' && r.getColumn() === 3) {
    Object.keys(TABLAS).forEach(t => cambiar(t, 1, v => igual(v[0], viejo) ? nuevo : null));
    cambiar('Datos', 1, v => igual(v[0], viejo) ? String(nuevo).trim().toLowerCase() : null);
  }
  if (hoja === 'Integrantes' && r.getColumn() === 2) {
    const familia = r.getSheet().getRange(r.getRow(), 1).getDisplayValue();
    cambiar('Tareas', 3, v => {
      const partes = v[2].split(/[,;]/).map(x => x.trim());
      return igual(v[0], familia) && partes.some(x => igual(x, viejo)) ? partes.map(x => igual(x, viejo) ? nuevo : x).join(', ') : null;
    });
  }
}

function describir_(e, op) {
  const n = (e.config.ninos.find(x => x.id === op.n) || {}).nombre || '';
  const t = e.config.tareas.find(x => x.id === op.t), pr = e.config.premios.find(x => x.id === op.p);
  if (op.k === 'marca' && t) return [limpio_(n), limpio_((op.v ? 'Hizo: ' : 'Desmarcó: ') + t.nombre)];
  if (op.k === 'canje' && pr) return [limpio_(n), 'Pidió el premio: ' + pr.nombre];
  if (op.k === 'bono') return [limpio_(n), 'Ajuste de estrellas: ' + (Number(op.v) || 0)];
  if (op.k === 'misionTermina') return ['Todos', 'Terminaron una misión relámpago'];
  return null;
}

/* Los días de hace más de 60 se suman al total para que los datos no crezcan sin límite. */
function compactar_(e) {
  const limite = Utilities.formatDate(new Date(Date.now() - 60 * 864e5), 'America/Bogota', 'yyyy-MM-dd');
  Object.keys(e.registro).filter(d => d < limite).forEach(d => {
    for (const n in e.registro[d]) for (const t in e.registro[d][n]) e.acumulado[n] = (e.acumulado[n] || 0) + e.registro[d][n][t];
    delete e.registro[d];
  });
}

const TROZO = 40000, TROZOS = 20; // una celda admite 50 000 caracteres
function filaDatos_(h, clave) {
  const i = h.getDataRange().getDisplayValues().findIndex((f, k) => k > 0 && f[0].toLowerCase() === clave);
  return i < 0 ? 0 : i + 1;
}
function leerDatos_(l, familia) {
  const clave = familia.toLowerCase(), h = l.getSheetByName('Datos'), i = filaDatos_(h, clave);
  let datos;
  if (i) datos = JSON.parse(h.getRange(i, 2, 1, TROZOS).getValues()[0].map(x => String(x).slice(1)).join('')); // cada trozo empieza por "~" para que Sheets siempre lo trate como texto
  else { datos = { e: estadoNuevo(), vistas: [] }; datos.e.config = JSON.parse(JSON.stringify(CONFIG_INICIAL)); }
  datos.e.config.nombre = familia;
  const ninos = filas_(l, 'Integrantes', clave).map((x, i) => TABLAS.Integrantes.leer(x.v, i));
  datos.e.config.ninos = ninos;
  datos.e.config.tareas = filas_(l, 'Tareas', clave).map((x, i) => TABLAS.Tareas.leer(x.v, i, ninos));
  datos.e.compras = filas_(l, 'Compras', clave).slice(0, 200).map(x => TABLAS.Compras.leer(x.v));
  return datos;
}
function guardarDatos_(l, clave, datos) {
  const h = l.getSheetByName('Datos'), s = JSON.stringify(datos), f = [clave];
  if (s.length > TROZO * TROZOS) throw new Error('Datos demasiado grandes');
  for (let k = 0; k < TROZOS; k++) { const x = s.substr(k * TROZO, TROZO); f.push(x ? '~' + x : ''); }
  h.getRange(filaDatos_(h, clave) || h.getLastRow() + 1, 1, 1, TROZOS + 1).setValues([f]);
}

/* ===== Reglas compartidas (copia de nucleo.js) ===== */
/* Reglas compartidas por la app y por Google Apps Script.
   Si cambias este archivo, copia el mismo cambio en google/Codigo.gs. */
const BONO_MISION = 2;
function estadoNuevo() {
  return { config: null, registro: {}, acumulado: {}, gastadas: {}, canjes: [], bonos: {}, compras: [], mision: null, misionRonda: 0 };
}
function ganadasDe(e, n) {
  let s = (e.acumulado[n] || 0) + (e.bonos[n] || 0);
  for (const d in e.registro) { const r = e.registro[d][n]; if (r) for (const t in r) s += r[t]; }
  return s;
}
function saldoDe(e, n) { return ganadasDe(e, n) - (e.gastadas[n] || 0); }
/* Aplica una acción al estado. Las acciones son pequeñas para que dos dispositivos no se borren cambios entre sí. */
function aplicar(e, op) {
  const c = e.config, idOk = x => typeof x === 'string' && /^[a-z0-9][\w-]{0,39}$/i.test(x) && x !== 'constructor';
  const hayNino = n => idOk(n) && c.ninos.some(x => x.id === n);
  const fechaOk = d => /^\d{4}-\d{2}-\d{2}$/.test(d);
  switch (op.k) {
    case 'marca': {
      const t = c.tareas.find(x => x.id === op.t);
      if (!t || !idOk(t.id) || !hayNino(op.n) || !fechaOk(op.d)) return;
      const dia = e.registro[op.d] = e.registro[op.d] || {}, r = dia[op.n] = dia[op.n] || {};
      if (op.v) { if (r[t.id] === undefined) r[t.id] = Number(t.estrellas) || 1; } else delete r[t.id];
      return;
    }
    case 'canje': {
      const p = c.premios.find(x => x.id === op.p);
      if (!p || !hayNino(op.n) || saldoDe(e, op.n) < p.costo) return;
      e.gastadas[op.n] = (e.gastadas[op.n] || 0) + Number(p.costo);
      e.canjes.push({ nino: op.n, id: p.id, nombre: p.nombre, icono: p.icono, costo: Number(p.costo), fecha: String(op.d).slice(0, 10) });
      e.canjes = e.canjes.slice(-100);
      return;
    }
    case 'bono': if (hayNino(op.n)) e.bonos[op.n] = (e.bonos[op.n] || 0) + (Number(op.v) || 0); return;
    case 'compraMas': if (idOk(op.c) && e.compras.length < 200) e.compras.push({ id: op.c, txt: String(op.txt).slice(0, 120), cant: String(op.cant || '').slice(0, 40), ok: false }); return;
    case 'compraEdita': { const x = e.compras.find(y => y.id === op.c); if (x && op.txt) { x.txt = String(op.txt).slice(0, 120); x.cant = String(op.cant || '').slice(0, 40); } return; }
    case 'compraOk': { const x = e.compras.find(y => y.id === op.c); if (x) x.ok = !!op.v; return; }
    case 'compraMenos': e.compras = e.compras.filter(x => !op.cs.includes(x.id)); return;
    case 'menu': c.menu = c.menu || {}; if (idOk(op.dia)) c.menu[op.dia] = String(op.txt).slice(0, 120); return;
    case 'misionInicia': if (!e.mision && idOk(op.m)) e.mision = { id: op.m, fin: Number(op.fin), asig: op.asig }; return;
    case 'misionCancela': if (e.mision && e.mision.id === op.m) e.mision = null; return;
    case 'misionTermina':
      if (!e.mision || e.mision.id !== op.m) return;
      c.ninos.forEach(n => { if (n.rol !== 'adulto') e.bonos[n.id] = (e.bonos[n.id] || 0) + BONO_MISION; });
      e.mision = null; e.misionRonda = (e.misionRonda || 0) + 1; return;
    case 'misionRota': e.misionRonda = (e.misionRonda || 0) + 1; return;
    case 'config': {
      const x = op.config;
      if (!x || !Array.isArray(x.ninos) || !Array.isArray(x.tareas) || !Array.isArray(x.premios)) return;
      // Conserva lo que se agregó en otro lado (la hoja u otro celular) y este dispositivo aún no conocía.
      if (c && op.conoce) ['ninos', 'tareas'].forEach(l => (c[l] || []).forEach(y => {
        if (!(op.conoce[l] || []).includes(y.id) && !x[l].some(z => z.id === y.id)) x[l].push(y);
      }));
      e.config = x; return;
    }
    case 'dia0': delete e.registro[op.d]; return;
    case 'restaura': { const cfg = e.config; Object.assign(e, estadoNuevo(), op.estado); e.config = e.config || cfg; return; }
  }
}
const CON_PIN = ['bono', 'config', 'dia0', 'restaura', 'compraMas', 'compraEdita', 'compraMenos'];
