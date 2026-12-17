const express = require('express');
const cors = require('cors');
const sqlite3 = require('sqlite3').verbose();
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

const db = new sqlite3.Database('./ventas.db');

db.run(`
  CREATE TABLE IF NOT EXISTS ventas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha TEXT NOT NULL,
    tipo TEXT NOT NULL CHECK (tipo IN ('Producto', 'Servicio')),
    concepto TEXT NOT NULL,
    cantidad INTEGER NOT NULL,
    precio_unitario REAL NOT NULL,
    total REAL NOT NULL,
    creado_en DATETIME DEFAULT CURRENT_TIMESTAMP
  )
`);

app.post('/api/ventas', (req, res) => {
  const { fecha, tipo, concepto, cantidad, precio_unitario } = req.body;
  const total = Number(cantidad) * Number(precio_unitario);
  const sql = `
    INSERT INTO ventas (fecha, tipo, concepto, cantidad, precio_unitario, total)
    VALUES (?, ?, ?, ?, ?, ?)
  `;
  db.run(sql, [fecha, tipo, concepto, cantidad, precio_unitario, total], function (err) {
    if (err) return res.status(500).json({ error: err.message });
    res.status(201).json({ id: this.lastID, fecha, tipo, concepto, cantidad, precio_unitario, total });
  });
});

app.get('/api/ventas', (req, res) => {
  const { inicio, fin } = req.query;
  let sql = 'SELECT * FROM ventas';
  const params = [];
  if (inicio && fin) {
    sql += ' WHERE fecha BETWEEN ? AND ?';
    params.push(inicio, fin);
  }
  sql += ' ORDER BY fecha DESC, id DESC';
  db.all(sql, params, (err, rows) => {
    if (err) return res.status(500).json({ error: err.message });
    res.json(rows);
  });
});

app.get('/api/ventas/excel', (req, res) => {
  const { inicio, fin } = req.query;
  let sql = 'SELECT fecha, tipo, concepto, cantidad, precio_unitario, total FROM ventas';
  const params = [];
  if (inicio && fin) {
    sql += ' WHERE fecha BETWEEN ? AND ?';
    params.push(inicio, fin);
  }
  sql += ' ORDER BY fecha DESC, id DESC';
  db.all(sql, params, async (err, rows) => {
    if (err) return res.status(500).json({ error: err.message });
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
  });
});

app.listen(3000, () => {
  console.log(`Servidor corriendo en el puerto ${PORT}`);
});