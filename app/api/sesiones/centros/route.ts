import { query } from "@/lib/db";
import { NextResponse } from "next/server";

export interface CentroFormacion {
  centro_formacion: string;
}

export async function GET() {
  const { rows } = await query<CentroFormacion>(
    `SELECT centro_formacion
     FROM sesiones
     GROUP BY centro_formacion
     ORDER BY centro_formacion`,
  );
  return NextResponse.json(rows);
}
