const express = require('express');
const cors = require('cors');
const { Pool } = require('pg');
const ExcelJS = require('exceljs');
const crypto = require('crypto');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

// Credenciales desde variables de entorno (con valores por defecto para pruebas locales)
const ADMIN_USER = process.env.ADMIN_USER || 'admin';
const ADMIN_PASS = process.env.ADMIN_PASS || '123456';
const AUTH_SECRET = process.env.AUTH_SECRET || 'cambia-esta-clave-secreta-en-render';

// Generar token simple firmado con HMAC-SHA256
function generarToken(usuario) {
  const payload = Buffer.from(JSON.stringify({ user: usuario, exp: Date.now() + 1000 * 60 * 60 * 24 * 7 })).toString('base64url'); // 7 días
  const firma = crypto.createHmac('sha256', AUTH_SECRET).update(payload).digest('base64url');
  return `${payload}.${firma}`;
}

function verificarToken(token) {
  if (!token) return null;
  const partes = token.split('.');
  if (partes.length !== 2) return null;
  const [payload, firma] = partes;
  const firmaEsperada = crypto.createHmac('sha256', AUTH_SECRET).update(payload).digest('base64url');
  if (firma !== firmaEsperada) return null;
  const datos = JSON.parse(Buffer.from(payload, 'base64url').toString());
  if (Date.now() > datos.exp) return null;
  return datos;
}

// Middleware para proteger las rutas de /api/ventas
function requiereAuth(req, res, next) {
  const authHeader = req.headers.authorization || '';
  const tokenHeader = authHeader.startsWith('Bearer ') ? authHeader.slice(7) : null;
  const token = tokenHeader || req.query.token; // query param para descargar Excel
  if (!verificarToken(token)) {
    return res.status(401).json({ error: 'No autorizado. Inicia sesión nuevamente.' });
  }
  next();
}

// Conexión a PostgreSQL
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false }
});

pool.query(`
  CREATE TABLE IF NOT EXISTS ventas (
    id SERIAL PRIMARY KEY,
    fecha DATE NOT NULL,
    tipo VARCHAR(20) NOT NULL CHECK (tipo IN ('Producto', 'Servicio')),
    concepto VARCHAR(200) NOT NULL,
    cantidad INTEGER NOT NULL,
    precio_unitario NUMERIC(10, 2) NOT NULL,
    total NUMERIC(10, 2) NOT NULL,
    creado_en TIMESTAMP DEFAULT CURRENT_TIMESTAMP
  )
`).catch(err => console.error('Error creando tabla:', err));

// --- LOGIN ---
app.post('/api/login', (req, res) => {
  const { usuario, password } = req.body;
  if (usuario === ADMIN_USER && password === ADMIN_PASS) {
    return res.json({ token: generarToken(usuario), usuario });
  }
  res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
});

// --- RUTAS PROTEGIDAS ---

// 1. Registrar una venta
app.post('/api/ventas', requiereAuth, async (req, res) => {
  try {
    const { fecha, tipo, concepto, cantidad, precio_unitario } = req.body;
    const total = Number(cantidad) * Number(precio_unitario);
    const result = await pool.query(
      `INSERT INTO ventas (fecha, tipo, concepto, cantidad, precio_unitario, total)
       VALUES ($1, $2, $3, $4, $5, $6) RETURNING *`,
      [fecha, tipo, concepto, cantidad, precio_unitario, total]
    );
    res.status(201).json(result.rows[0]);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 2. Listar ventas
app.get('/api/ventas', requiereAuth, async (req, res) => {
  try {
    const { inicio, fin } = req.query;
    let sql = "SELECT id, TO_CHAR(fecha, 'YYYY-MM-DD') AS fecha, tipo, concepto, cantidad, precio_unitario, total FROM ventas";
    const params = [];

    if (inicio && fin) {
      sql += ' WHERE fecha BETWEEN $1 AND $2';
      params.push(inicio, fin);
    }
    sql += ' ORDER BY fecha DESC, id DESC';

    const result = await pool.query(sql, params);
    res.json(result.rows);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 3. Editar una venta
app.put('/api/ventas/:id', requiereAuth, async (req, res) => {
  try {
    const { id } = req.params;
    const { fecha, tipo, concepto, cantidad, precio_unitario } = req.body;
    const total = Number(cantidad) * Number(precio_unitario);
    const result = await pool.query(
      `UPDATE ventas
       SET fecha = $1, tipo = $2, concepto = $3, cantidad = $4, precio_unitario = $5, total = $6
       WHERE id = $7 RETURNING *`,
      [fecha, tipo, concepto, cantidad, precio_unitario, total, id]
    );
    if (result.rows.length === 0) {
      return res.status(404).json({ error: 'Venta no encontrada' });
    }
    res.json(result.rows[0]);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 4. Eliminar una venta
app.delete('/api/ventas/:id', requiereAuth, async (req, res) => {
  try {
    const { id } = req.params;
    const result = await pool.query('DELETE FROM ventas WHERE id = $1 RETURNING id', [id]);
    if (result.rows.length === 0) {
      return res.status(404).json({ error: 'Venta no encontrada' });
    }
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 5. Descargar Excel
app.get('/api/ventas/excel', requiereAuth, async (req, res) => {
  try {
    const { inicio, fin } = req.query;
    let sql = "SELECT TO_CHAR(fecha, 'YYYY-MM-DD') AS fecha, tipo, concepto, cantidad, precio_unitario, total FROM ventas";
    const params = [];

    if (inicio && fin) {
      sql += ' WHERE fecha BETWEEN $1 AND $2';
      params.push(inicio, fin);
    }
    sql += ' ORDER BY fecha DESC, id DESC';

    const result = await pool.query(sql, params);
    const rows = result.rows;

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Ventas');
    sheet.columns = [
      { header: 'Fecha', key: 'fecha', width: 15 },
      { header: 'Tipo', key: 'tipo', width: 15 },
      { header: 'Concepto', key: 'concepto', width: 35 },
      { header: 'Cantidad', key: 'cantidad', width: 12 },
      { header: 'Precio Unitario', key: 'precio_unitario', width: 16 },
      { header: 'Total', key: 'total', width: 16 },
    ];

    sheet.getRow(1).font = { bold: true };
    rows.forEach((row) => sheet.addRow(row));

    const totalGeneral = rows.reduce((sum, r) => sum + Number(r.total), 0);
    const totalRow = sheet.addRow({ concepto: 'TOTAL GENERAL', total: totalGeneral });
    totalRow.font = { bold: true };

    const nombreArchivo = inicio && fin ? `ventas_${inicio}_a_${fin}.xlsx` : 'ventas_todas.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${nombreArchivo}"`);

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Ruta ligera para mantener despierto el servidor (no gasta base de datos)
app.get('/ping', (req, res) => {
  res.status(200).send('OK');
});

const PORT = process.env.PORT || 10000;
app.listen(PORT, '0.0.0.0', () => {
  console.log(`Servidor corriendo en el puerto ${PORT}`);
});