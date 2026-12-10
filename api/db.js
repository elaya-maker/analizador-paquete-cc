import pg from 'pg';

const { Pool } = pg;

const globalForPg = globalThis;

function createPool() {
  const connectionString = process.env.DATABASE_URL;
  if (!connectionString) {
    throw new Error('Falta la variable de entorno DATABASE_URL');
  }

  return new Pool({
    connectionString,
    ssl: { rejectUnauthorized: false },
  });
}

export const pool = globalForPg.__pgPool || createPool();

if (process.env.NODE_ENV !== 'production') {
  globalForPg.__pgPool = pool;
}

export function normalizeHouseId(value) {
  return String(value || '')
    .trim()
    .toLowerCase();
}
