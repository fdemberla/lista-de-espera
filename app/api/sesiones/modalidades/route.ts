import { query } from "@/lib/db";
import { NextResponse } from "next/server";

export async function GET() {
  const { rows } = await query<{ modalidad_formacion: string }>(
    `SELECT modalidad_formacion
     FROM sesiones
     GROUP BY modalidad_formacion
     ORDER BY modalidad_formacion`,
  );
  return NextResponse.json(rows);
}
