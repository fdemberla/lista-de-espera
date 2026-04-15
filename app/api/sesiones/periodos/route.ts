import { query } from "@/lib/db";
import { NextResponse } from "next/server";

export interface Periodo {
  anio_sesion: number;
  periodo: string;
}

export async function GET() {
  const { rows } = await query<Periodo>(
    `SELECT anio_sesion, periodo
     FROM sesiones
     GROUP BY anio_sesion, periodo
     ORDER BY anio_sesion DESC, periodo DESC`,
  );
  return NextResponse.json(rows);
}
