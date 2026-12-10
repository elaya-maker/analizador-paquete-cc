import { pool, normalizeHouseId } from './_db.js';

export default async function handler(req, res) {
  try {
    if (req.method === 'GET') {
      const houseId = normalizeHouseId(req.query.house_id || req.query.houseId);
      if (!houseId) {
        return res.status(400).json({ error: 'Se requiere house_id' });
      }

      const { rows } = await pool.query(
        `SELECT house_id, umbral_usd, titulo_reporte, updated_at
         FROM configuracion_casas
         WHERE LOWER(house_id) = $1
         LIMIT 1`,
        [houseId]
      );

      return res.status(200).json({ config: rows[0] || null });
    }

    if (req.method === 'POST' || req.method === 'PUT') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
      const houseId = normalizeHouseId(body.house_id || body.houseId);
      if (!houseId) {
        return res.status(400).json({ error: 'Se requiere house_id' });
      }

      const rawUmbral = body.umbral_usd ?? body.umbralUsd ?? 5;
      const umbralUsd = Number.isFinite(Number(rawUmbral)) ? Number(rawUmbral) : 5;
      const tituloReporte = String(body.titulo_reporte ?? body.tituloReporte ?? '').trim();

      const { rows } = await pool.query(
        `INSERT INTO configuracion_casas (house_id, umbral_usd, titulo_reporte, updated_at)
         VALUES ($1, $2, $3, NOW())
         ON CONFLICT (house_id)
         DO UPDATE SET
           umbral_usd = EXCLUDED.umbral_usd,
           titulo_reporte = EXCLUDED.titulo_reporte,
           updated_at = NOW()
         RETURNING house_id, umbral_usd, titulo_reporte, updated_at`,
        [houseId, umbralUsd, tituloReporte]
      );

      return res.status(200).json({ config: rows[0] });
    }

    res.setHeader('Allow', 'GET, POST, PUT');
    return res.status(405).json({ error: 'Método no permitido' });
  } catch (err) {
    console.error('Error en /api/config:', err);
    return res.status(500).json({ error: err.message || 'Error interno en /api/config' });
  }
}
