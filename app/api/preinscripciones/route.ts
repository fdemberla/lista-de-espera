import { query } from "@/lib/db";
import { NextRequest, NextResponse } from "next/server";

const MAX_PAGE_SIZE = 100;
const DEFAULT_PAGE_SIZE = 25;

function buildWhereClause(searchParams: URLSearchParams) {
  const anio = searchParams.get("anio_sesion");
  const periodo = searchParams.get("periodo");
  const centrosParam = searchParams.getAll("centro_formacion");
  const areasParam = searchParams.getAll("area_nombre");
  const modalidad = searchParams.get("modalidad_formacion");
  const turno = searchParams.get("turno");
  const nombreCurso = searchParams.get("nombre_curso");

  if (!anio || !periodo) return null;

  const anioNum = Number(anio);
  if (!Number.isInteger(anioNum) || anioNum < 1900 || anioNum > 2100)
    return null;

  const whereParts = ["anio_sesion = $1", "periodo = $2"];
  const params: unknown[] = [anioNum, periodo];

  if (centrosParam.length > 0) {
    params.push(centrosParam);
    whereParts.push(`centro_formacion = ANY($${params.length}::text[])`);
  }

  if (areasParam.length > 0) {
    params.push(areasParam);
    whereParts.push(`area_nombre = ANY($${params.length}::text[])`);
  }

  if (modalidad) {
    params.push(modalidad);
    whereParts.push(`modalidad_formacion = $${params.length}`);
  }

  if (turno) {
    params.push(turno);
    whereParts.push(`turno = $${params.length}`);
  }

  if (nombreCurso) {
    params.push(`%${nombreCurso}%`);
    whereParts.push(`nombre_curso ILIKE $${params.length}`);
  }

  return { whereClause: whereParts.join(" AND "), params };
}

export async function GET(request: NextRequest) {
  const { searchParams } = request.nextUrl;

  const filters = buildWhereClause(searchParams);
  if (!filters) {
    return NextResponse.json(
      { error: "Se requieren anio_sesion y periodo válidos." },
      { status: 400 },
    );
  }

  const { whereClause, params } = filters;

  // Check if this is an export request (no pagination)
  const exportAll = searchParams.get("export") === "true";
  const exportSession = searchParams.get("export_sesion");

  if (exportAll) {
    const { rows } = await query(
      `SELECT *
       FROM preinscripciones_no_matriculadas
       WHERE ${whereClause}
       ORDER BY numero_sesion`,
      params,
    );
    return NextResponse.json({ rows });
  }

  if (exportSession) {
    params.push(exportSession);
    const { rows } = await query(
      `SELECT *
       FROM preinscripciones_no_matriculadas
       WHERE ${whereClause}
         AND numero_sesion = $${params.length}
       ORDER BY numero_sesion`,
      params,
    );
    return NextResponse.json({ rows });
  }

  // Pagination (by distinct sessions, not rows)
  const page = Math.max(0, Number(searchParams.get("page") ?? 0));
  const pageSize = Math.min(
    MAX_PAGE_SIZE,
    Math.max(1, Number(searchParams.get("pageSize") ?? DEFAULT_PAGE_SIZE)),
  );
  const offset = page * pageSize;

  // Count distinct sessions and fetch the current page of sessions + all their rows
  const [countResult, dataResult] = await Promise.all([
    query<{ total: string }>(
      `SELECT COUNT(DISTINCT numero_sesion)::text AS total
       FROM preinscripciones_no_matriculadas
       WHERE ${whereClause}`,
      params,
    ),
    query(
      `SELECT *
       FROM preinscripciones_no_matriculadas
       WHERE ${whereClause}
         AND numero_sesion IN (
           SELECT DISTINCT numero_sesion
           FROM preinscripciones_no_matriculadas
           WHERE ${whereClause}
           ORDER BY numero_sesion
           LIMIT $${params.length + 1} OFFSET $${params.length + 2}
         )
       ORDER BY numero_sesion`,
      [...params, pageSize, offset],
    ),
  ]);

  return NextResponse.json({
    rows: dataResult.rows,
    totalSessions: Number(countResult.rows[0].total),
    page,
    pageSize,
  });
}
