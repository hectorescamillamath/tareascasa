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
