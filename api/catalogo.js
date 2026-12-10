import { pool, normalizeHouseId } from './_db.js';

export default async function handler(req, res) {
  try {
    if (req.method === 'GET') {
      const houseId = normalizeHouseId(req.query.house_id || req.query.houseId);
      const queryText = houseId
        ? `SELECT * FROM cuentas_catalogo WHERE LOWER(house_id) = $1 ORDER BY 1 ASC`
        : `SELECT * FROM cuentas_catalogo ORDER BY 1 ASC`;
      const params = houseId ? [houseId] : [];

      const { rows } = await pool.query(queryText, params);
      return res.status(200).json({ cuentas: rows });
    }

    if (req.method === 'POST') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
      const houseId = normalizeHouseId(body.house_id || body.houseId);
      const cuenta = String(body.cuenta || body.codigo || '').trim();
      const descripcion = String(body.descripcion || body.nombre || '').trim();

      if (!houseId || !cuenta) {
        return res.status(400).json({ error: 'Se requieren house_id y cuenta' });
      }

      const { rows } = await pool.query(
        `INSERT INTO cuentas_catalogo (house_id, cuenta, descripcion)
         VALUES ($1, $2, $3)
         ON CONFLICT (house_id, cuenta)
         DO UPDATE SET descripcion = EXCLUDED.descripcion
         RETURNING *`,
        [houseId, cuenta, descripcion]
      );

      return res.status(200).json({ item: rows[0] });
    }

    if (req.method === 'DELETE') {
      const houseId = normalizeHouseId(req.query.house_id || req.query.houseId);
      const cuenta = String(req.query.cuenta || '').trim();
      if (!houseId || !cuenta) {
        return res.status(400).json({ error: 'Se requieren house_id y cuenta' });
      }

      await pool.query(
        `DELETE FROM cuentas_catalogo WHERE LOWER(house_id) = $1 AND cuenta = $2`,
        [houseId, cuenta]
      );

      return res.status(200).json({ ok: true });
    }

    res.setHeader('Allow', 'GET, POST, DELETE');
    return res.status(405).json({ error: 'Método no permitido' });
  } catch (err) {
    console.error('Error en /api/catalogo:', err);
    return res.status(500).json({ error: err.message || 'Error interno en /api/catalogo' });
  }
}
