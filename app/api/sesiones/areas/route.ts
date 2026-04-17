import { query } from "@/lib/db";
import { NextResponse } from "next/server";

export interface AreaFormacion {
  area_nombre: string;
}

export async function GET() {
  const { rows } = await query<AreaFormacion>(
    `SELECT area_nombre
     FROM sesiones
     GROUP BY area_nombre
     ORDER BY area_nombre`,
  );
  return NextResponse.json(rows);
}
