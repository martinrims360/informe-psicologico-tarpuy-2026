import express from 'express';
import pg from 'pg';
import multer from 'multer';
import * as XLSX from 'xlsx';
import crypto from 'crypto';
import { execFile } from 'child_process';
import { promisify } from 'util';
import fs from 'fs/promises';
import os from 'os';
import path from 'path';

// Word -> PDF con LibreOffice (una conversión a la vez)
const run = promisify(execFile);
let cola = Promise.resolve();
const aPdf = buf => (cola = cola.catch(() => {}).then(async () => {
  const d = await fs.mkdtemp(path.join(os.tmpdir(), 'cv-'));
  try {
    await fs.writeFile(path.join(d, 'in.docx'), buf);
    await run('soffice', ['--headless', '--norestore', `-env:UserInstallation=file://${d}/perfil`, '--convert-to', 'pdf', '--outdir', d, path.join(d, 'in.docx')], { timeout: 120000 });
    return await fs.readFile(path.join(d, 'in.pdf'));
  } finally { fs.rm(d, { recursive: true, force: true }).catch(() => {}); }
}));

const pool = new pg.Pool({ connectionString: process.env.DATABASE_URL, ssl: { rejectUnauthorized: false }, max: 5 });
await pool.query(`create table if not exists estudiantes(
  id uuid primary key default gen_random_uuid(), dni text unique not null,
  apellidos text not null, nombres text not null, nivel text not null, grado int not null, aula text not null,
  informe bytea, informe_at timestamptz, leido_at timestamptz)`);

await pool.query("alter table estudiantes add column if not exists tipo text default 'pdf', add column if not exists informe_html text");

const app = express();
app.set('trust proxy', 1);
app.use(express.json());
app.use(express.static('public', { extensions: ['html'] }));
const up = multer({ storage: multer.memoryStorage(), limits: { fileSize: 8 * 1024 * 1024, files: 60 } });
const h = f => (q, s) => f(q, s).catch(e => { console.error(e); s.status(500).json({ error: 'Error del servidor' }); });
const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
const isId = id => /^[0-9a-f-]{36}$/.test(id);
const NIV = { Inicial: [3, 5], Primaria: [1, 6], Secundaria: [1, 5] };
const lbl = r => r.nivel === 'Inicial' ? `${r.grado} años (Inicial)` : `${r.grado}.º de ${r.nivel}`;
const COLS = 'id,dni,apellidos,nombres,nivel,grado,aula,(informe is not null) as tiene,tipo';
const pub = r => ({ id: r.id, dni: r.dni, apellidos: r.apellidos, nombres: r.nombres, grado: lbl(r), aula: r.aula, disponible: r.tiene, tipo: r.tipo });

// límite simple de consultas por IP
const hits = new Map();
const limit = (req, res, next) => {
  const now = Date.now(), k = req.ip, a = (hits.get(k) || []).filter(t => now - t < 60000);
  a.push(now); hits.set(k, a);
  if (a.length > 30) return res.status(429).json({ error: 'Demasiadas consultas. Intenta en un minuto.' });
  next();
};

// ---------- Padres ----------
app.get('/api/buscar', limit, h(async (req, res) => {
  const dni = String(req.query.dni || '').trim();
  let r;
  if (/^\d{8}$/.test(dni)) r = await pool.query(`select ${COLS} from estudiantes where dni=$1`, [dni]);
  else {
    const t = norm(req.query.q).replace(/[^a-z0-9 ]/g, '').split(/\s+/).filter(x => x.length > 1);
    if (t.length < 2) return res.status(400).json({ error: 'Escribe al menos un apellido y un nombre.' });
    const w = t.map((_, i) => `translate(lower(apellidos||' '||nombres),'áéíóúñ','aeioun') like $${i + 1}`).join(' and ');
    r = await pool.query(`select ${COLS} from estudiantes where ${w} order by apellidos,nombres limit 8`, t.map(x => `%${x}%`));
  }
  res.json(r.rows.map(pub));
}));

async function pdfDe(id) {
  const { rows } = await pool.query('select informe,tipo from estudiantes where id=$1', [id]);
  const r = rows[0];
  if (!r?.informe) return null;
  if (r.tipo !== 'docx') return r.informe;
  const pdf = await aPdf(r.informe); // informes Word subidos antes: se convierten la primera vez
  await pool.query("update estudiantes set informe=$2,tipo='pdf',informe_html=null where id=$1", [id, pdf]);
  return pdf;
}

app.get('/api/informe/:id', h(async (req, res) => {
  if (!isId(req.params.id)) return res.sendStatus(404);
  const pdf = await pdfDe(req.params.id);
  if (!pdf) return res.sendStatus(404);
  res.set({ 'Content-Type': 'application/pdf', 'Content-Disposition': 'inline; filename="informe.pdf"', 'Cache-Control': 'private, no-store' });
  res.send(pdf);
}));

app.post('/api/leido/:id', h(async (req, res) => {
  if (!isId(req.params.id)) return res.sendStatus(404);
  await pool.query('update estudiantes set leido_at=coalesce(leido_at,now()) where id=$1 and informe is not null', [req.params.id]);
  res.json({ ok: true });
}));

app.get('/api/descargar/:id', h(async (req, res) => {
  if (!isId(req.params.id)) return res.sendStatus(404);
  const { rows } = await pool.query('select dni,leido_at from estudiantes where id=$1', [req.params.id]);
  const r = rows[0];
  if (!r) return res.sendStatus(404);
  if (!r.leido_at) return res.status(403).send('Confirma la lectura del informe antes de descargarlo.');
  const pdf = await pdfDe(req.params.id);
  if (!pdf) return res.sendStatus(404);
  res.set({ 'Content-Type': 'application/pdf', 'Content-Disposition': `attachment; filename="Informe_Psicologico_2027_${r.dni}.pdf"` });
  res.send(pdf);
}));

// ---------- Administrador ----------
const SECRET = process.env.SESSION_SECRET || process.env.ADMIN_PASSWORD || '';
const sign = v => crypto.createHmac('sha256', SECRET).update(v).digest('hex');
const same = (a, b) => crypto.timingSafeEqual(Buffer.from(sign(a)), Buffer.from(sign(b)));
const adm = (req, res, next) => {
  const m = /(?:^|; )adm=([^;]+)/.exec(req.headers.cookie || '');
  if (m && SECRET) { const [exp, sig] = m[1].split('.'); if (+exp > Date.now() && sig === sign(exp)) return next(); }
  res.status(401).json({ error: 'Sesión no válida' });
};

app.post('/api/admin/login', limit, (req, res) => {
  const p = process.env.ADMIN_PASSWORD;
  if (!p || !same(String(req.body.password || ''), p)) return res.status(401).json({ error: 'Contraseña incorrecta' });
  const exp = String(Date.now() + 8 * 3600e3);
  res.cookie('adm', `${exp}.${sign(exp)}`, { httpOnly: true, secure: true, sameSite: 'strict', maxAge: 8 * 3600e3 });
  res.json({ ok: true });
});
app.post('/api/admin/logout', (req, res) => { res.clearCookie('adm'); res.json({ ok: true }); });

app.get('/api/admin/resumen', adm, h(async (req, res) => {
  const { rows } = await pool.query('select count(*)::int total, count(informe)::int con_informe, count(leido_at)::int leidos from estudiantes');
  res.json(rows[0]);
}));

app.get('/api/admin/estudiantes', adm, h(async (req, res) => {
  const q = `%${norm(req.query.q).replace(/[^a-z0-9 ]/g, '')}%`;
  const { rows } = await pool.query(`select ${COLS},leido_at from estudiantes
    where dni like $1 or translate(lower(apellidos||' '||nombres),'áéíóúñ','aeioun') like $1
    order by nivel desc,grado,aula,apellidos limit 100`, [q]);
  res.json(rows.map(r => ({ ...pub(r), leido: !!r.leido_at })));
}));

app.delete('/api/admin/estudiantes/:id', adm, h(async (req, res) => {
  if (isId(req.params.id)) await pool.query('delete from estudiantes where id=$1', [req.params.id]);
  res.json({ ok: true });
}));

app.post('/api/admin/estudiantes', adm, up.single('archivo'), h(async (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'Adjunta un archivo Excel o CSV.' });
  const wb = XLSX.read(req.file.buffer, { type: 'buffer' });
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '', raw: false });
  const ok = [], err = [];
  rows.forEach((r, i) => {
    const o = {};
    for (const k in r) o[norm(k).replace(/[^a-z]/g, '')] = String(r[k]).trim();
    const dni = (o.dni || '').replace(/\D/g, '').padStart(8, '0');
    const nv = norm(o.nivel); const niv = nv[0]?.toUpperCase() + nv.slice(1);
    const g = parseInt(o.grado), au = (o.aula || o.seccion || '').toUpperCase(), rg = NIV[niv];
    if (!/^\d{8}$/.test(dni) || dni === '00000000' || !o.apellidos || !o.nombres || !au || !rg || !(g >= rg[0] && g <= rg[1])) err.push(i + 2);
    else ok.push([dni, o.apellidos.toUpperCase(), o.nombres.toUpperCase(), niv, g, au]);
  });
  const c = await pool.connect();
  try {
    await c.query('begin');
    for (const v of ok) await c.query(`insert into estudiantes(dni,apellidos,nombres,nivel,grado,aula) values($1,$2,$3,$4,$5,$6)
      on conflict(dni) do update set apellidos=$2,nombres=$3,nivel=$4,grado=$5,aula=$6`, v);
    await c.query('commit');
  } catch (e) { await c.query('rollback'); throw e; } finally { c.release(); }
  res.json({ importados: ok.length, filasConError: err.slice(0, 30), totalErrores: err.length });
}));

app.post('/api/admin/informes', adm, up.array('pdfs', 60), h(async (req, res) => {
  let ok = 0; const sinEstudiante = [], invalidos = [], sinDni = [];
  for (const f of req.files || []) {
    const dni = (f.originalname.match(/(?<!\d)\d{8}(?!\d)/) || [])[0];
    if (!dni) { sinDni.push(f.originalname); continue; }
    const b = f.buffer.subarray(0, 4).toString(); let pdf = f.buffer;
    const esDoc = b.startsWith('PK') || (f.buffer[0] === 0xD0 && f.buffer[1] === 0xCF);
    if (b !== '%PDF') {
      if (!esDoc) { invalidos.push(f.originalname); continue; }
      try { pdf = await aPdf(f.buffer); } catch (e) { console.error(e); invalidos.push(f.originalname); continue; }
    }
    const r = await pool.query("update estudiantes set informe=$2,tipo='pdf',informe_html=null,informe_at=now(),leido_at=null where dni=$1", [dni, pdf]);
    r.rowCount ? ok++ : sinEstudiante.push(f.originalname);
  }
  res.json({ subidos: ok, sinEstudiante, invalidos, sinDni });
}));

app.get('/api/admin/plantilla', adm, (req, res) => {
  res.set({ 'Content-Type': 'text/csv; charset=utf-8', 'Content-Disposition': 'attachment; filename="plantilla_estudiantes.csv"' });
  res.send('\ufeffDNI,APELLIDOS,NOMBRES,NIVEL,GRADO,AULA\n12345678,PEREZ GARCIA,JUAN CARLOS,Inicial,3,A\n87654321,LOPEZ RUIZ,ANA MARIA,Primaria,1,B\n11223344,TORRES DIAZ,LUIS,Secundaria,5,C\n');
});

app.listen(process.env.PORT || 8080, () => console.log('Listo'));
