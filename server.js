const express = require('express');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const multer = require('multer');
const XLSX = require('xlsx');
const session = require('express-session');

const app = express();
const PORT = process.env.PORT || 7000;

// DATA_DIR: carpeta donde se guardan datos y adjuntos.
// En la nube (Render) se apunta a un disco persistente con la variable DATA_DIR.
const DATA_DIR = process.env.DATA_DIR || __dirname;
const CRM_PATH = path.join(DATA_DIR, 'crm_data.json');
const UPLOADS_DIR = path.join(DATA_DIR, 'uploads');
if (!fs.existsSync(UPLOADS_DIR)) fs.mkdirSync(UPLOADS_DIR, { recursive: true });

// ===== Usuarios (login) =====
// Se pueden definir por variable de entorno CRM_USERS="user1:pass1,user2:pass2"
// o editar la lista por defecto de abajo.
function cargarUsuarios() {
  const env = process.env.CRM_USERS;
  if (env) {
    const u = {};
    env.split(',').forEach(par => {
      const [user, pass] = par.split(':');
      if (user && pass) u[user.trim()] = pass.trim();
    });
    if (Object.keys(u).length) return u;
  }
  // Usuarios por defecto (CÁMBIALOS): usuario -> contraseña
  return {
    'admin': 'Tronex2026',
  };
}
const USUARIOS = cargarUsuarios();

app.use(cors());
app.use(express.json());
app.use(session({
  secret: process.env.SESSION_SECRET || 'tronex-crm-cambia-esto',
  resave: false,
  saveUninitialized: false,
  cookie: { maxAge: 1000 * 60 * 60 * 12 }, // 12 horas
}));

// Almacenamiento de adjuntos por cliente
const uploadFiles = multer({
  storage: multer.diskStorage({
    destination: (req, file, cb) => cb(null, UPLOADS_DIR),
    filename: (req, file, cb) => {
      const unique = Date.now() + '-' + Math.round(Math.random() * 1e6);
      cb(null, unique + '-' + Buffer.from(file.originalname, 'latin1').toString('utf8'));
    },
  }),
  limits: { fileSize: 25 * 1024 * 1024 }, // 25 MB
});

// Importacion de Excel (en memoria)
const uploadExcel = multer({ storage: multer.memoryStorage(), limits: { fileSize: 25 * 1024 * 1024 } });

// ===== Autenticación =====
app.get('/login', (req, res) => res.sendFile(path.join(__dirname, 'public', 'login.html')));

app.post('/api/login', (req, res) => {
  const { usuario, password } = req.body || {};
  if (USUARIOS[usuario] && USUARIOS[usuario] === password) {
    req.session.user = usuario;
    return res.json({ ok: true, usuario });
  }
  res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
});

app.post('/api/logout', (req, res) => {
  req.session.destroy(() => res.json({ ok: true }));
});

app.get('/api/me', (req, res) => {
  if (req.session && req.session.user) return res.json({ usuario: req.session.user });
  res.status(401).json({ error: 'No autenticado' });
});

// Puerta de autenticación: todo lo que sigue requiere sesión iniciada
function requireAuth(req, res, next) {
  if (req.session && req.session.user) return next();
  if (req.path.startsWith('/api/')) return res.status(401).json({ error: 'No autorizado' });
  return res.redirect('/login');
}
app.use(requireAuth);

// A partir de aquí, rutas protegidas
app.use(express.static('public'));
app.use('/uploads', express.static(UPLOADS_DIR));

// Etapas canonicas + probabilidad de cierre (para forecast)
const STAGES = ['PROSPECCION', 'CONTACTO INICIAL', 'PROPUESTA', 'NEGOCIACION', 'CIERRE'];
const STAGE_PROB = {
  'PROSPECCION': 0.10,
  'CONTACTO INICIAL': 0.25,
  'PROPUESTA': 0.50,
  'NEGOCIACION': 0.75,
  'CIERRE': 1.00,
};

// Metas mensuales (tomadas de la hoja INDICADORES del Excel)
const METAS = {
  contactos_nuevos: 8,
  ventas: 409043695,
  tasa_cierre: 0.40,
  win_rate: 0.30,
  ticket_promedio: 7000000,
};

const MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];

function esEfectiva(l) {
  return String(l.estado_cierre || '').trim().toUpperCase().startsWith('EFECTIV');
}
function esDeclinada(l) {
  return String(l.estado_cierre || '').trim().toUpperCase().startsWith('DECLINAD');
}

// Fecha "clave" = fecha en que el negocio llegó a su etapa actual.
// Se usa para agrupar/filtrar por mes.
const FECHA_POR_ETAPA = {
  'PROSPECCION': 'fecha_prospeccion',
  'CONTACTO INICIAL': 'fecha_contacto',
  'PROPUESTA': 'fecha_propuesta',
  'NEGOCIACION': 'fecha_negociacion',
  'CIERRE': 'fecha_cierre',
};
// Solo acepta fechas ISO válidas (YYYY-MM-DD); el Excel traía textos sucios
function fechaValida(f) {
  return (typeof f === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(f)) ? f : null;
}
function fechaClave(l) {
  const campo = FECHA_POR_ETAPA[l.etapa];
  // Fecha de la etapa actual; si falta o es inválida, cae a la siguiente disponible
  const candidatos = [l[campo], l.fecha_cierre, l.fecha_negociacion,
                      l.fecha_propuesta, l.fecha_contacto, l.fecha_prospeccion];
  for (const c of candidatos) {
    const v = fechaValida(c);
    if (v) return v;
  }
  return null;
}
function mesDe(l) {
  const f = fechaClave(l);
  return f ? String(f).slice(0, 7) : null; // YYYY-MM
}

// Filtra leads por mes (YYYY-MM). Sin mes o 'todos' => todos los leads.
function leadsDelMes(mes) {
  if (!mes || mes === 'todos') return leads;
  return leads.filter(l => mesDe(l) === mes);
}

// ---- Carga / inicializacion de datos ----
let leads = [];

function loadData() {
  if (fs.existsSync(CRM_PATH)) {
    leads = JSON.parse(fs.readFileSync(CRM_PATH, 'utf8'));
    return;
  }
  // Arranca vacío: los datos se cargan importando Excel o creando negocios
  leads = [];
  saveData();
}

function saveData() {
  fs.writeFileSync(CRM_PATH, JSON.stringify(leads, null, 2), 'utf8');
}

loadData();

// ---- Helpers ----
function findLead(id) {
  return leads.find(l => l.id === parseInt(id));
}

// ---- API ----
app.get('/api/leads', (req, res) => {
  res.json(leadsDelMes(req.query.mes));
});

app.get('/api/config', (req, res) => {
  res.json({ stages: STAGES, prob: STAGE_PROB });
});

// Lista de meses presentes en los datos (para el selector)
app.get('/api/meses', (req, res) => {
  const set = new Set();
  leads.forEach(l => { const m = mesDe(l); if (m) set.add(m); });
  const meses = [...set].sort().map(ym => {
    const [y, m] = ym.split('-');
    return { value: ym, label: `${MESES[parseInt(m) - 1]} ${y}` };
  });
  res.json(meses);
});

// Crear un nuevo negocio / lead
app.post('/api/leads', (req, res) => {
  const b = req.body || {};
  if (!b.empresa && !b.nombre) {
    return res.status(400).json({ error: 'Se requiere empresa o contacto' });
  }
  const etapa = STAGES.includes(b.etapa) ? b.etapa : 'PROSPECCION';
  const hoy = new Date().toISOString().slice(0, 10);

  // Mapea la fecha de entrada al campo de fecha de la etapa inicial
  const fechaPorEtapa = {
    'PROSPECCION': 'fecha_prospeccion',
    'CONTACTO INICIAL': 'fecha_contacto',
    'PROPUESTA': 'fecha_propuesta',
    'NEGOCIACION': 'fecha_negociacion',
    'CIERRE': 'fecha_cierre',
  };

  const nextId = leads.reduce((max, l) => Math.max(max, l.id), 0) + 1;
  const nuevo = {
    id: nextId,
    empresa: b.empresa || null,
    nombre: b.nombre || null,
    proyecto: b.proyecto || null,
    telefono: b.telefono || null,
    direccion: b.direccion || null,
    ciudad: b.ciudad || null,
    email: b.email || null,
    kw: b.kw ? parseFloat(String(b.kw).replace(/[^0-9.]/g, '')) || null : null,
    etapa,
    fecha_prospeccion: null,
    fecha_contacto: null,
    fecha_propuesta: null,
    num_oferta: b.num_oferta || null,
    valor: b.valor ? parseInt(String(b.valor).replace(/[^0-9]/g, '')) || null : null,
    ultimo_seguimiento: null,
    fecha_negociacion: null,
    fecha_cierre: null,
    estado_cierre: null,
    valor_cierre: null,
    comentarios: [],
    adjuntos: [],
    historial: [{ etapa, fecha: new Date().toISOString() }],
  };
  // Fecha de entrada
  nuevo[fechaPorEtapa[etapa]] = b.fecha || hoy;

  leads.push(nuevo);
  saveData();
  res.status(201).json(nuevo);
});

// --- Importar Excel ---
function nextId() {
  return leads.reduce((max, l) => Math.max(max, l.id), 0) + 1;
}
// Normaliza cualquier texto de etapa a una de las 5 canónicas (con sinónimos).
// Si no hay etapa o no se reconoce, devuelve null (el importador pondrá PROSPECCION).
function normStage(v) {
  if (!v) return null;
  const k = String(v).trim().toUpperCase().replace(/\s+/g, ' ');
  if (STAGES.includes(k)) return k;
  const n = k.normalize('NFD').replace(/[̀-ͯ]/g, ''); // sin acentos
  if (n.includes('PROSPEC') || n === 'NUEVO' || n.includes('PROSPECTO')) return 'PROSPECCION';
  if (n.includes('CONTACT')) return 'CONTACTO INICIAL';
  if (n.includes('PROPUESTA') || n.includes('COTIZ')) return 'PROPUESTA';
  if (n.includes('NEGOCIA')) return 'NEGOCIACION';
  if (n.includes('CIERRE') || n.includes('GANAD') || n.includes('PERDID') ||
      n.includes('CERRAD') || n.includes('EFECTIV') || n.includes('DECLINAD')) return 'CIERRE';
  return null; // desconocida
}
function toNum(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return Math.round(v);
  const n = parseInt(String(v).replace(/[^0-9]/g, ''));
  return isNaN(n) ? null : n;
}
// Numérico con decimales (para kWp)
function toDecimal(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v).replace(/[^0-9.]/g, ''));
  return isNaN(n) ? null : n;
}
function celdaFecha(v) {
  if (!v) return null;
  // XLSX con cellDates entrega objetos Date; usar UTC para evitar desfase de día
  if (v instanceof Date) {
    const y = v.getUTCFullYear(), m = v.getUTCMonth() + 1, d = v.getUTCDate();
    return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }
  const s = String(v).trim();
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : null;
}
function celdaTexto(v) {
  return (v === null || v === undefined || String(v).trim() === '') ? null : String(v).trim();
}
// Normaliza un encabezado: minúsculas, sin acentos, sin espacios extra
function normHeader(h) {
  return String(h || '').toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ').trim();
}
// Detecta a qué campo del CRM corresponde cada encabezado
function campoDeHeader(h) {
  const n = normHeader(h);
  if (!n) return null;
  if (n.includes('proyecto')) return 'proyecto';           // "Nombre del proyecto"
  if (n.includes('compani') || n.includes('empresa')) return 'empresa';
  if (n === 'nombre' || n.includes('contacto') && !n.includes('fecha')) return 'nombre';
  if (n.includes('telefono') || n.includes('celular')) return 'telefono';
  if (n.includes('direccion')) return 'direccion';
  if (n.includes('ciudad')) return 'ciudad';
  if (n.includes('email') || n.includes('correo')) return 'email';
  if (n.includes('etapa')) return 'etapa';
  if (n.includes('kwp') || n === 'kw' || n.includes('kilovatio') || n.includes('kilowatt') || /\bkwp?\b/.test(n)) return 'kw';
  if (n.includes('oferta')) return 'num_oferta';
  if (n.includes('estado') && n.includes('cierre')) return 'estado_cierre';
  if (n.includes('valor') && n.includes('cierre')) return 'valor_cierre';
  if (n.includes('valor')) return 'valor';
  if (n.includes('prospe')) return 'fecha_prospeccion';
  if (n.includes('fecha') && n.includes('contacto')) return 'fecha_contacto';
  if (n.includes('fecha') && n.includes('propuesta')) return 'fecha_propuesta';
  if (n.includes('fecha') && n.includes('negociacion')) return 'fecha_negociacion';
  if (n.includes('fecha') && n.includes('cierre')) return 'fecha_cierre';
  if (n.includes('seguimiento')) return 'ultimo_seguimiento';
  return null;
}
const CAMPOS_FECHA = ['fecha_prospeccion','fecha_contacto','fecha_propuesta',
                      'fecha_negociacion','fecha_cierre','ultimo_seguimiento'];
const CAMPOS_TEXTO = ['empresa','nombre','proyecto','telefono','direccion',
                      'ciudad','email','num_oferta','estado_cierre'];

app.post('/api/import', uploadExcel.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'No se recibió archivo' });
  try {
    const wb = XLSX.read(req.file.buffer, { type: 'buffer', cellDates: true });
    // Buscar la hoja "PIPELINE" o la primera con la columna de etapa
    let sheetName = wb.SheetNames.find(n => n.toUpperCase().includes('PIPELINE')) || wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });

    // Encontrar la fila de encabezado (la que contiene "Etapa del Embudo" / "etapa")
    let headerIdx = rows.findIndex(r =>
      r.some(c => c && normHeader(c).includes('etapa')));
    if (headerIdx === -1) headerIdx = 2; // fallback: fila 3

    // Mapear cada columna a su campo según el encabezado
    const headerRow = rows[headerIdx];
    const colMap = {}; // indice de columna -> campo
    const usados = new Set();
    headerRow.forEach((h, idx) => {
      const campo = campoDeHeader(h);
      if (campo && !usados.has(campo)) { colMap[idx] = campo; usados.add(campo); }
    });

    // Índices de columnas identificadoras
    const idxEtapa = Object.keys(colMap).find(k => colMap[k] === 'etapa');
    const idxEmpresa = Object.keys(colMap).find(k => colMap[k] === 'empresa');
    const idxNombre = Object.keys(colMap).find(k => colMap[k] === 'nombre');
    const idxProyecto = Object.keys(colMap).find(k => colMap[k] === 'proyecto');

    const nuevos = [];
    let filasVacias = 0, sinEtapa = 0;
    for (let i = headerIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r) { filasVacias++; continue; }

      // Una fila es un negocio si tiene empresa, contacto o proyecto (no exige etapa)
      const empresa = idxEmpresa !== undefined ? celdaTexto(r[idxEmpresa]) : null;
      const nombre = idxNombre !== undefined ? celdaTexto(r[idxNombre]) : null;
      const proyecto = idxProyecto !== undefined ? celdaTexto(r[idxProyecto]) : null;
      if (!empresa && !nombre && !proyecto) { filasVacias++; continue; } // fila realmente vacía

      // Etapa: si falta o no se reconoce, entra a PROSPECCION (no se pierde el negocio)
      let etapa = idxEtapa !== undefined ? normStage(r[idxEtapa]) : null;
      if (!etapa) { etapa = 'PROSPECCION'; sinEtapa++; }

      const lead = {
        id: nextId() + nuevos.length,
        empresa, nombre, proyecto, telefono: null, direccion: null,
        ciudad: null, email: null, kw: null, etapa,
        fecha_prospeccion: null, fecha_contacto: null, fecha_propuesta: null,
        num_oferta: null, valor: null, ultimo_seguimiento: null,
        fecha_negociacion: null, fecha_cierre: null, estado_cierre: null, valor_cierre: null,
        comentarios: [], adjuntos: [],
        historial: [{ etapa, fecha: new Date().toISOString() }],
      };

      // Rellenar el resto de campos según el mapeo de columnas
      for (const [idx, campo] of Object.entries(colMap)) {
        if (['etapa', 'empresa', 'nombre', 'proyecto'].includes(campo)) continue;
        const cell = r[idx];
        if (CAMPOS_FECHA.includes(campo)) lead[campo] = celdaFecha(cell);
        else if (campo === 'kw') lead[campo] = toDecimal(cell);
        else if (campo === 'valor' || campo === 'valor_cierre') lead[campo] = toNum(cell);
        else if (CAMPOS_TEXTO.includes(campo)) lead[campo] = celdaTexto(cell);
      }
      nuevos.push(lead);
    }

    if (nuevos.length === 0) {
      return res.status(400).json({ error: 'No se encontró ningún negocio. Revisa que el archivo tenga la columna COMPAÑIA/NOMBRE con datos.' });
    }

    const modo = req.query.modo || 'agregar';
    if (modo === 'reemplazar') leads = nuevos;
    else leads = leads.concat(nuevos);

    saveData();
    // Columnas reconocidas (para feedback)
    const columnas = [...new Set(Object.values(colMap))];
    res.json({
      importados: nuevos.length, total: leads.length, hoja: sheetName,
      columnas, filasVacias, sinEtapa
    });
  } catch (err) {
    res.status(500).json({ error: 'Error leyendo el Excel: ' + err.message });
  }
});

// --- Adjuntos por cliente (PDF / Excel) ---
app.post('/api/leads/:id/files', uploadFiles.single('file'), (req, res) => {
  const lead = findLead(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Lead no encontrado' });
  if (!req.file) return res.status(400).json({ error: 'No se recibió archivo' });

  lead.adjuntos = lead.adjuntos || [];
  const adj = {
    id: Date.now(),
    nombre: Buffer.from(req.file.originalname, 'latin1').toString('utf8'),
    archivo: req.file.filename,
    tipo: req.file.mimetype,
    tamano: req.file.size,
    fecha: new Date().toISOString(),
  };
  lead.adjuntos.push(adj);
  saveData();
  res.status(201).json(adj);
});

app.delete('/api/leads/:id/files/:fileId', (req, res) => {
  const lead = findLead(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Lead no encontrado' });
  lead.adjuntos = lead.adjuntos || [];
  const idx = lead.adjuntos.findIndex(a => a.id === parseInt(req.params.fileId));
  if (idx === -1) return res.status(404).json({ error: 'Adjunto no encontrado' });

  const [removed] = lead.adjuntos.splice(idx, 1);
  // Borrar archivo físico
  const fp = path.join(UPLOADS_DIR, removed.archivo);
  if (fs.existsSync(fp)) { try { fs.unlinkSync(fp); } catch (e) {} }
  saveData();
  res.json({ ok: true });
});

// Cambiar etapa de un lead
app.post('/api/leads/:id/stage', (req, res) => {
  const lead = findLead(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Lead no encontrado' });

  const { etapa } = req.body;
  if (!STAGES.includes(etapa)) return res.status(400).json({ error: 'Etapa invalida' });

  lead.etapa = etapa;
  lead.historial = lead.historial || [];
  lead.historial.push({ etapa, fecha: new Date().toISOString() });
  saveData();
  res.json(lead);
});

// Agregar comentario
app.post('/api/leads/:id/comments', (req, res) => {
  const lead = findLead(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Lead no encontrado' });

  const { texto, autor } = req.body;
  if (!texto || !texto.trim()) return res.status(400).json({ error: 'Comentario vacio' });

  lead.comentarios = lead.comentarios || [];
  lead.comentarios.push({
    texto: texto.trim(),
    autor: autor || 'Usuario',
    fecha: new Date().toISOString(),
  });
  saveData();
  res.json(lead);
});

// Actualizar fechas de un lead
app.post('/api/leads/:id/dates', (req, res) => {
  const lead = findLead(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Lead no encontrado' });

  const dateFields = ['fecha_prospeccion', 'fecha_contacto', 'fecha_propuesta',
                      'fecha_negociacion', 'fecha_cierre', 'ultimo_seguimiento'];
  dateFields.forEach(f => {
    if (f in req.body) lead[f] = req.body[f] || null;
  });
  saveData();
  res.json(lead);
});

// Actualizar datos generales de un lead (info editable)
app.post('/api/leads/:id', (req, res) => {
  const lead = findLead(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Lead no encontrado' });

  const b = req.body || {};
  const textFields = ['empresa', 'nombre', 'proyecto', 'telefono', 'ciudad', 'email',
                      'direccion', 'num_oferta', 'estado_cierre'];
  textFields.forEach(f => {
    if (f in b) lead[f] = (b[f] === '' ? null : b[f]);
  });
  // Valor: numerico entero
  if ('valor' in b) {
    const v = parseInt(String(b.valor).replace(/[^0-9]/g, ''));
    lead.valor = isNaN(v) ? null : v;
  }
  // KW: numerico (permite decimales)
  if ('kw' in b) {
    const k = parseFloat(String(b.kw).replace(/[^0-9.]/g, ''));
    lead.kw = isNaN(k) ? null : k;
  }
  saveData();
  res.json(lead);
});

// Estadisticas por etapa
app.get('/api/stats', (req, res) => {
  const data = leadsDelMes(req.query.mes);
  const stages = {};
  STAGES.forEach(s => { stages[s] = { count: 0, totalValue: 0 }; });

  data.forEach(l => {
    const s = l.etapa;
    if (stages[s]) {
      stages[s].count += 1;
      stages[s].totalValue += (l.valor || 0);
    }
  });

  res.json({ stages, total: data.length });
});

// Forecast: valor ponderado por probabilidad de etapa
app.get('/api/forecast', (req, res) => {
  const data = leadsDelMes(req.query.mes);
  const byStage = {};
  STAGES.forEach(s => { byStage[s] = { valor: 0, ponderado: 0, count: 0 }; });

  let totalPonderado = 0;
  let totalPipeline = 0;

  data.forEach(l => {
    const s = l.etapa;
    const valor = l.valor || 0;
    // En CIERRE, respetar estado (DECLINADA = perdido)
    let prob = STAGE_PROB[s] || 0;
    if (s === 'CIERRE' && l.estado_cierre) {
      const est = String(l.estado_cierre).trim().toUpperCase();
      if (est.startsWith('DECLINAD')) prob = 0;
      else if (est.startsWith('EFECTIV')) prob = 1;
    }
    const ponderado = valor * prob;
    if (byStage[s]) {
      byStage[s].valor += valor;
      byStage[s].ponderado += ponderado;
      byStage[s].count += 1;
    }
    totalPonderado += ponderado;
    totalPipeline += valor;
  });

  res.json({ byStage, totalPonderado, totalPipeline });
});

// Forecast mensual: valor por mes de fecha de cierre esperada (hoja FORECAST)
app.get('/api/forecast-mensual', (req, res) => {
  // Solo negocios abiertos o por cerrar (no declinados)
  const meses = {}; // 'YYYY-MM' -> { valor, count, deals:[] }
  let sinFecha = { valor: 0, count: 0 };

  leads.forEach(l => {
    if (esDeclinada(l)) return;
    const valor = l.valor || 0;
    // fecha esperada de cierre
    const fecha = l.fecha_cierre || l.fecha_negociacion || null;
    if (!fecha) {
      sinFecha.valor += valor;
      sinFecha.count += 1;
      return;
    }
    const ym = String(fecha).slice(0, 7); // YYYY-MM
    if (!meses[ym]) meses[ym] = { valor: 0, count: 0 };
    meses[ym].valor += valor;
    meses[ym].count += 1;
  });

  // Ordenar cronologicamente
  const ordenados = Object.keys(meses).sort().map(ym => {
    const [y, m] = ym.split('-');
    return {
      ym,
      label: `${MESES[parseInt(m) - 1]} ${y}`,
      valor: meses[ym].valor,
      count: meses[ym].count,
    };
  });

  res.json({ meses: ordenados, sinFecha });
});

// Indicadores de gestion con metas (hoja INDICADORES)
app.get('/api/indicadores', (req, res) => {
  const data = leadsDelMes(req.query.mes);
  // Efectivas / declinadas se identifican por estado_cierre en cualquier etapa
  const efectivas = data.filter(esEfectiva);
  const declinadas = data.filter(esDeclinada);
  const cerradas = efectivas.length + declinadas.length;

  // Ventas cerradas (valor efectivo)
  const ventasValor = efectivas.reduce((s, l) => s + (l.valor || 0), 0);
  // Ofertas: leads con num_oferta
  const conOferta = data.filter(l => l.num_oferta).length;

  const tasaCierre = cerradas ? efectivas.length / cerradas : 0;
  const winRate = conOferta ? efectivas.length / conOferta : 0;
  const ticket = efectivas.length ? ventasValor / efectivas.length : 0;

  // Contactos nuevos = leads que entraron a CONTACTO INICIAL o mas (con fecha_contacto)
  const contactosNuevos = data.filter(l => l.fecha_contacto).length;

  const pct = (r, m) => (m ? r / m : 0);

  res.json({
    indicadores: [
      { nombre: 'Contactos Nuevos', meta: METAS.contactos_nuevos, resultado: contactosNuevos,
        cumplimiento: pct(contactosNuevos, METAS.contactos_nuevos), formato: 'num' },
      { nombre: 'Cumplimiento en Ventas', meta: METAS.ventas, resultado: ventasValor,
        cumplimiento: pct(ventasValor, METAS.ventas), formato: 'money' },
      { nombre: 'Tasa de Cierre', meta: METAS.tasa_cierre, resultado: tasaCierre,
        cumplimiento: pct(tasaCierre, METAS.tasa_cierre), formato: 'pct' },
      { nombre: 'Win Rate', meta: METAS.win_rate, resultado: winRate,
        cumplimiento: pct(winRate, METAS.win_rate), formato: 'pct' },
      { nombre: 'Ticket Promedio', meta: METAS.ticket_promedio, resultado: ticket,
        cumplimiento: pct(ticket, METAS.ticket_promedio), formato: 'money' },
    ],
    resumen: {
      ventasCount: efectivas.length,
      declinadasCount: declinadas.length,
      ofertasCount: conOferta,
    }
  });
});

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.listen(PORT, () => {
  console.log(`TRONEX CRM corriendo en http://localhost:${PORT} | ${leads.length} leads`);
});
