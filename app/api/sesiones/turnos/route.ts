import { query } from "@/lib/db";
import { NextResponse } from "next/server";

export async function GET() {
  const { rows } = await query<{ turno: string }>(
    `SELECT turno
     FROM sesiones
     GROUP BY turno
     ORDER BY turno`,
  );
  return NextResponse.json(rows);
}
