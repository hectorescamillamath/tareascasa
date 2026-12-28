/**
 * Casa en Equipo — datos en línea en una hoja de Google.
 * 1. Pega este código en Extensiones > Apps Script de una hoja nueva.
 * 2. Ejecuta la función "instalar" y autoriza.
 * 3. Implementar > Nueva implementación > Aplicación web
 *    (Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario).
 * El código de familia y el PIN quedan en la pestaña "Familias"; allí se pueden cambiar.
 */
const CODIGO_INICIAL = 'CAMBIA-EL-CODIGO';
const PIN_INICIAL = 'CAMBIA-EL-PIN';
const CONFIG_INICIAL = {
 "nombre": "Familia Demo",
 "ninos": [
  {
   "id": "sofi",
   "nombre": "Sofi",
   "avatar": "🦊",
   "color": "#f97316"
  },
  {
   "id": "tomas",
   "nombre": "Tomás",
   "avatar": "🐢",
   "color": "#0ea5e9"
  }
 ],
 "tareas": [
  {
   "id": "cama",
   "nombre": "Tender la cama",
   "icono": "🛏️",
   "momento": "manana",
   "estrellas": 1,
   "ninos": [
    "sofi",
    "tomas"
   ]
  },
  {
   "id": "dientes-m",
   "nombre": "Cepillarse los dientes",
   "icono": "🪥",
   "momento": "manana",
   "estrellas": 1,
   "ninos": [
    "sofi",
    "tomas"
   ]
  },
  {
   "id": "maleta",
   "nombre": "Alistar la maleta",
   "icono": "🎒",
   "momento": "manana",
   "estrellas": 2,
   "ninos": [
    "sofi"
   ]
  },
  {
   "id": "tareas",
   "nombre": "Hacer las tareas del colegio",
   "icono": "📚",
   "momento": "tarde",
   "estrellas": 3,
   "ninos": [
    "sofi",
    "tomas"
   ]
  },
  {
   "id": "juguetes",
   "nombre": "Recoger los juguetes",
   "icono": "🧸",
   "momento": "tarde",
   "estrellas": 2,
   "ninos": [
    "tomas"
   ]
  },
  {
   "id": "mesa",
   "nombre": "Poner la mesa",
   "icono": "🍽️",
   "momento": "noche",
   "estrellas": 2,
   "ninos": [
    "sofi",
    "tomas"
   ]
  },
  {
   "id": "pijama",
   "nombre": "Ponerse la pijama",
   "icono": "🌙",
   "momento": "noche",
   "estrellas": 1,
   "ninos": [
    "tomas"
   ]
  },
  {
   "id": "dientes-n",
   "nombre": "Cepillarse antes de dormir",
   "icono": "🪥",
   "momento": "noche",
   "estrellas": 1,
   "ninos": [
    "sofi",
    "tomas"
   ]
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
  if (l.getSheetByName('Familias')) return; // ya instalado: no toca los datos
  const f = l.insertSheet('Familias');
  f.getRange('A:B').setNumberFormat('@');
  f.getRange(1, 1, 2, 2).setValues([['Código de familia', 'PIN de papás'], [CODIGO_INICIAL, PIN_INICIAL]]);
  const h = l.insertSheet('Historial');
  h.getRange(1, 1, 1, 4).setValues([['Fecha', 'Familia', 'Quién', 'Qué pasó']]);
  const d = l.insertSheet('Datos');
  d.getRange('A:Z').setNumberFormat('@');
  d.getRange(1, 1, 1, 2).setValues([['Código', 'Datos de la app (no editar)']]);
  const e = estadoNuevo(); e.config = CONFIG_INICIAL;
  guardarDatos_(l, CODIGO_INICIAL, { e: e, vistas: [] });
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
  const codigo = String(p.codigo || '').trim().toLowerCase();
  const fila = l.getSheetByName('Familias').getDataRange().getDisplayValues().slice(1)
    .find(f => f[0].trim() && f[0].trim().toLowerCase() === codigo);
  if (!fila) { falla('codigo'); return { ok: false, error: 'codigo' }; }
  const kPin = 'pin-' + codigo;
  const pinBien = x => {
    if (fallos(kPin) >= 10) return false;
    const ok = !!fila[1] && String(x || '') === fila[1].trim();
    if (!ok) falla(kPin);
    return ok;
  };
  if (p.accion === 'pin') return pinBien(p.pin) ? { ok: true } : { ok: false, error: fallos(kPin) >= 10 ? 'espera' : 'pin' };

  const ops = Array.isArray(p.ops) ? p.ops.slice(0, 50) : [];
  if (!ops.length) return { ok: true, estado: leerDatos_(l, codigo).e, rechazadas: 0 };
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const datos = leerDatos_(l, codigo), linea = []; let rechazadas = 0;
    ops.forEach(op => {
      if (!op || datos.vistas.indexOf(op.id) >= 0) return; // ya se había recibido
      if (CON_PIN.indexOf(op.k) >= 0 && !pinBien(op.pin)) { rechazadas++; return; }
      delete op.pin;
      const texto = describir_(datos.e, op);
      aplicar(datos.e, op);
      datos.vistas.push(op.id);
      if (texto) linea.push([new Date(), codigo].concat(texto));
    });
    datos.vistas = datos.vistas.slice(-300);
    compactar_(datos.e);
    guardarDatos_(l, codigo, datos);
    if (linea.length) {
      const h = l.getSheetByName('Historial');
      if (h) h.getRange(h.getLastRow() + 1, 1, linea.length, 4).setValues(linea);
    }
    return { ok: true, estado: datos.e, rechazadas: rechazadas };
  } finally { SpreadsheetApp.flush(); candado.releaseLock(); }
}

function describir_(e, op) {
  const n = (e.config.ninos.find(x => x.id === op.n) || {}).nombre || '';
  const t = e.config.tareas.find(x => x.id === op.t), pr = e.config.premios.find(x => x.id === op.p);
  const limpio = s => String(s).replace(/^[=+\-@]/, "'$&"); // evita que un texto se lea como fórmula
  if (op.k === 'marca' && t) return [limpio(n), limpio((op.v ? 'Hizo: ' : 'Desmarcó: ') + t.nombre)];
  if (op.k === 'canje' && pr) return [limpio(n), 'Pidió el premio: ' + pr.nombre];
  if (op.k === 'bono') return [limpio(n), 'Ajuste de estrellas: ' + (Number(op.v) || 0)];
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
function filaDatos_(h, codigo) {
  const i = h.getDataRange().getDisplayValues().findIndex((f, k) => k > 0 && f[0].toLowerCase() === codigo);
  return i < 0 ? 0 : i + 1;
}
function leerDatos_(l, codigo) {
  const h = l.getSheetByName('Datos'), i = filaDatos_(h, codigo);
  if (!i) { const e = estadoNuevo(); e.config = JSON.parse(JSON.stringify(CONFIG_INICIAL)); return { e: e, vistas: [] }; }
  // cada trozo empieza por "~" para que Sheets siempre lo trate como texto
  return JSON.parse(h.getRange(i, 2, 1, TROZOS).getValues()[0].map(x => String(x).slice(1)).join(''));
}
function guardarDatos_(l, codigo, datos) {
  const h = l.getSheetByName('Datos'), s = JSON.stringify(datos), f = [codigo];
  if (s.length > TROZO * TROZOS) throw new Error('Datos demasiado grandes');
  for (let k = 0; k < TROZOS; k++) { const x = s.substr(k * TROZO, TROZO); f.push(x ? '~' + x : ''); }
  h.getRange(filaDatos_(h, codigo) || h.getLastRow() + 1, 1, 1, TROZOS + 1).setValues([f]);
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
    case 'compraMas': if (idOk(op.c) && e.compras.length < 200) e.compras.push({ id: op.c, txt: String(op.txt).slice(0, 120), ok: false }); return;
    case 'compraOk': { const x = e.compras.find(y => y.id === op.c); if (x) x.ok = !!op.v; return; }
    case 'compraMenos': e.compras = e.compras.filter(x => !op.cs.includes(x.id)); return;
    case 'menu': c.menu = c.menu || {}; if (idOk(op.dia)) c.menu[op.dia] = String(op.txt).slice(0, 120); return;
    case 'misionInicia': if (!e.mision && idOk(op.m)) e.mision = { id: op.m, fin: Number(op.fin), asig: op.asig }; return;
    case 'misionCancela': if (e.mision && e.mision.id === op.m) e.mision = null; return;
    case 'misionTermina':
      if (!e.mision || e.mision.id !== op.m) return;
      c.ninos.forEach(n => { e.bonos[n.id] = (e.bonos[n.id] || 0) + BONO_MISION; });
      e.mision = null; e.misionRonda = (e.misionRonda || 0) + 1; return;
    case 'misionRota': e.misionRonda = (e.misionRonda || 0) + 1; return;
    case 'config': if (op.config && Array.isArray(op.config.ninos) && Array.isArray(op.config.tareas) && Array.isArray(op.config.premios)) e.config = op.config; return;
    case 'dia0': delete e.registro[op.d]; return;
    case 'restaura': { const cfg = e.config; Object.assign(e, estadoNuevo(), op.estado); e.config = e.config || cfg; return; }
  }
}
const CON_PIN = ['bono', 'config', 'dia0', 'restaura'];
