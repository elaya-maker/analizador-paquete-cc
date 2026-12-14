import { pool, normalizeHouseId } from './db.js';

export default async function handler(req, res) {
  try {
    if (req.method === 'GET') {
      const houseId = normalizeHouseId(req.query.house_id || req.query.houseId);
      const queryText = houseId
        ? `SELECT * FROM analisis_historial WHERE LOWER(house_id) = $1 ORDER BY created_at DESC NULLS LAST`
        : `SELECT * FROM analisis_historial ORDER BY created_at DESC NULLS LAST`;
      const params = houseId ? [houseId] : [];

      const { rows } = await pool.query(queryText, params);
      return res.status(200).json({ historial: rows });
    }

    if (req.method === 'POST') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
      const houseId = normalizeHouseId(body.house_id || body.houseId);
      if (!houseId) {
        return res.status(400).json({ error: 'Se requiere house_id' });
      }

      const data = body.payload || body;
      const archivoNombre = data.archivo_nombre ?? data.fileName ?? data.nombre_archivo ?? null;
      if (!archivoNombre) {
        return res.status(400).json({ error: 'Se requiere archivo_nombre' });
      }

      const tituloReporte = data.titulo_reporte ?? data.reportTitle ?? null;
      const asientosTotal = Number(data.asientos_total ?? data.asientosAnalizados ?? 0);
      const lineasTotal = Number(data.lineas_total ?? data.lineasAnalizadas ?? 0);
      const conciliados = Number(data.conciliados ?? 0);
      const incidencias = Number(data.incidencias ?? data.conIncidencias ?? 0);
      const totalUsd = Number(data.total_usd ?? data.totalUsd ?? 0);
      const totalVes = Number(data.total_ves ?? data.totalVes ?? 0);
      const usuarioEmail = data.usuario_email ?? data.userEmail ?? data.email ?? null;

      const { rows } = await pool.query(
        `INSERT INTO analisis_historial (
           house_id,
           archivo_nombre,
           titulo_reporte,
           asientos_total,
           lineas_total,
           conciliados,
           incidencias,
           total_usd,
           total_ves,
           usuario_email,
           created_at
         )
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, NOW())
         RETURNING *`,
        [
          houseId,
          archivoNombre,
          tituloReporte,
          asientosTotal,
          lineasTotal,
          conciliados,
          incidencias,
          totalUsd,
          totalVes,
          usuarioEmail,
        ]
      );

      return res.status(201).json({ registro: rows[0] });
    }

    res.setHeader('Allow', 'GET, POST');
    return res.status(405).json({ error: 'Método no permitido' });
  } catch (err) {
    console.error('Error en /api/historial:', err);
    return res.status(500).json({ error: err.message || 'Error interno en /api/historial' });
  }
}
