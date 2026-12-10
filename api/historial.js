import { pool, normalizeHouseId } from './_db.js';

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

      const payload = body.payload || body;
      const { rows } = await pool.query(
        `INSERT INTO analisis_historial (house_id, resumen, created_at)
         VALUES ($1, $2::jsonb, NOW())
         RETURNING *`,
        [houseId, JSON.stringify(payload)]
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
