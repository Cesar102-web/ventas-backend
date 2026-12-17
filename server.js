const express = require('express');
const cors = require('cors');
const { Pool } = require('pg');
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

// Conexión permanente a PostgreSQL usando la variable de entorno DATABASE_URL
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false }
});

// Crear la tabla automáticamente si no existe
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

// 1. Registrar una venta
app.post('/api/ventas', async (req, res) => {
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

// 2. Listar ventas (con filtro opcional por fechas)
app.get('/api/ventas', async (req, res) => {
  try {
    const { inicio, fin } = req.query;
    let sql = 'SELECT id, TO_CHAR(fecha, \'YYYY-MM-DD\') AS fecha, tipo, concepto, cantidad, precio_unitario, total FROM ventas';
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

// 3. Descargar Excel filtrado por fechas
app.get('/api/ventas/excel', async (req, res) => {
  try {
    const { inicio, fin } = req.query;
    let sql = 'SELECT TO_CHAR(fecha, \'YYYY-MM-DD\') AS fecha, tipo, concepto, cantidad, precio_unitario, total FROM ventas';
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

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Servidor corriendo en el puerto ${PORT}`);
});