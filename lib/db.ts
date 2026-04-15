import { Pool, QueryResult, QueryResultRow } from "pg";

const pool = new Pool({
  host: process.env.PGHOST,
  port: Number(process.env.PGPORT ?? 5432),
  database: process.env.PGDATABASE,
  user: process.env.PGUSER,
  password: process.env.PGPASSWORD,
  ssl: process.env.PGSSL === "true" ? { rejectUnauthorized: true } : undefined,
});

/**
 * Executes a parameterised query against the PostgreSQL database.
 *
 * @param text  - SQL statement with $1, $2 … placeholders
 * @param params - Values to bind to the placeholders
 */
export async function query<T extends QueryResultRow = QueryResultRow>(
  text: string,
  params?: unknown[],
): Promise<QueryResult<T>> {
  const client = await pool.connect();
  try {
    return await client.query<T>(text, params);
  } finally {
    client.release();
  }
}

/**
 * Returns the underlying connection pool (useful for transactions).
 */
export function getPool(): Pool {
  return pool;
}
