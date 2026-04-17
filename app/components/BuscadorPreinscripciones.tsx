"use client";

import { useEffect, useMemo, useState, useCallback } from "react";
import {
  useReactTable,
  getCoreRowModel,
  createColumnHelper,
  type PaginationState,
} from "@tanstack/react-table";
import * as XLSX from "xlsx";
import {
  ArrowDownTrayIcon,
  MagnifyingGlassIcon,
  XCircleIcon,
} from "@heroicons/react/24/outline";
import Table from "./Table";
import { BASE_PATH } from "@/lib/basepath";

interface Periodo {
  anio_sesion: number;
  periodo: string;
}

interface CentroFormacion {
  centro_formacion: string;
}

interface AreaFormacion {
  area_nombre: string;
}

type Fila = Record<string, unknown>;

interface SessionRow {
  anio_sesion: unknown;
  numero_sesion: unknown;
  nombre_curso: unknown;
  periodo: unknown;
  modalidad_formacion: unknown;
  centro_formacion: unknown;
  turno: unknown;
  userRows: Fila[];
}

interface ApiResponse {
  rows: Fila[];
  totalSessions: number;
  page: number;
  pageSize: number;
}

const SESSION_COLUMNS = [
  "anio_sesion",
  "numero_sesion",
  "nombre_curso",
  "periodo",
  "modalidad_formacion",
  "centro_formacion",
  "turno",
] as const;

const EXCLUDED_USER_COLUMNS = new Set([
  "hora_inicio",
  "estado_sesion",
  "fecha_inicio_real",
  "fecha_fin_real",
  "hora_fin",
]);

const PAGE_SIZE_OPTIONS = [10, 25, 50, 100];

function downloadExcel(rows: Fila[], filename: string) {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Datos");
  XLSX.writeFile(wb, `${filename}.xlsx`);
}

export default function BuscadorPreinscripciones() {
  const [periodos, setPeriodos] = useState<Periodo[]>([]);
  const [centros, setCentros] = useState<CentroFormacion[]>([]);
  const [areas, setAreas] = useState<AreaFormacion[]>([]);
  const [modalidades, setModalidades] = useState<string[]>([]);
  const [turnos, setTurnos] = useState<string[]>([]);
  const [selectedPeriodo, setSelectedPeriodo] = useState("");
  const [selectedCentros, setSelectedCentros] = useState<string[]>([]);
  const [selectedAreas, setSelectedAreas] = useState<string[]>([]);
  const [selectedModalidad, setSelectedModalidad] = useState("");
  const [selectedTurno, setSelectedTurno] = useState("");
  const [nombreCurso, setNombreCurso] = useState("");
  const [data, setData] = useState<Fila[]>([]);
  const [totalSessions, setTotalSessions] = useState(0);
  const [loading, setLoading] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [searched, setSearched] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [pagination, setPagination] = useState<PaginationState>({
    pageIndex: 0,
    pageSize: 25,
  });
  const [expandedSessions, setExpandedSessions] = useState<Set<string>>(
    new Set(),
  );

  const [currentParams, setCurrentParams] = useState<URLSearchParams | null>(
    null,
  );

  useEffect(() => {
    Promise.all([
      fetch(`${BASE_PATH}/api/sesiones/periodos`).then((r) => r.json()),
      fetch(`${BASE_PATH}/api/sesiones/centros`).then((r) => r.json()),
      fetch(`${BASE_PATH}/api/sesiones/areas`).then((r) => r.json()),
      fetch(`${BASE_PATH}/api/sesiones/modalidades`).then((r) => r.json()),
      fetch(`${BASE_PATH}/api/sesiones/turnos`).then((r) => r.json()),
    ]).then(
      ([p, c, a, m, t]: [
        Periodo[],
        CentroFormacion[],
        AreaFormacion[],
        { modalidad_formacion: string }[],
        { turno: string }[],
      ]) => {
        setPeriodos(p);
        setCentros(c);
        setSelectedCentros(c.map((cf) => cf.centro_formacion));
        setAreas(a);
        setSelectedAreas(a.map((af) => af.area_nombre));
        setModalidades(m.map((x) => x.modalidad_formacion));
        setTurnos(t.map((x) => x.turno));
        if (p.length > 0) {
          setSelectedPeriodo(`${p[0].anio_sesion}|${p[0].periodo}`);
        }
      },
    );
  }, []);

  const toggleCentro = (centro: string) => {
    setSelectedCentros((prev) =>
      prev.includes(centro)
        ? prev.filter((c) => c !== centro)
        : [...prev, centro],
    );
  };

  const toggleTodos = () => {
    if (selectedCentros.length === centros.length) {
      setSelectedCentros([]);
    } else {
      setSelectedCentros(centros.map((c) => c.centro_formacion));
    }
  };

  const toggleArea = (area: string) => {
    setSelectedAreas((prev) =>
      prev.includes(area) ? prev.filter((a) => a !== area) : [...prev, area],
    );
  };

  const toggleTodasLasAreas = () => {
    if (selectedAreas.length === areas.length) {
      setSelectedAreas([]);
    } else {
      setSelectedAreas(areas.map((a) => a.area_nombre));
    }
  };

  const buildFilterParams = useCallback(() => {
    if (!selectedPeriodo) return null;
    const [anio, periodo] = selectedPeriodo.split("|");
    const params = new URLSearchParams({ anio_sesion: anio, periodo });
    const todosSelec = selectedCentros.length === centros.length;
    if (!todosSelec) {
      selectedCentros.forEach((c) => params.append("centro_formacion", c));
    }
    const todasAreas = selectedAreas.length === areas.length;
    if (!todasAreas) {
      selectedAreas.forEach((a) => params.append("area_nombre", a));
    }
    if (selectedModalidad) params.set("modalidad_formacion", selectedModalidad);
    if (selectedTurno) params.set("turno", selectedTurno);
    if (nombreCurso.trim()) params.set("nombre_curso", nombreCurso.trim());
    return params;
  }, [
    selectedPeriodo,
    selectedCentros,
    centros.length,
    selectedAreas,
    areas.length,
    selectedModalidad,
    selectedTurno,
    nombreCurso,
  ]);

  const fetchPage = useCallback(
    async (params: URLSearchParams, pageIndex: number, pageSize: number) => {
      setLoading(true);
      setError(null);
      try {
        params.set("page", String(pageIndex));
        params.set("pageSize", String(pageSize));
        const res = await fetch(`${BASE_PATH}/api/preinscripciones?${params}`);
        if (!res.ok) {
          const body = await res.json();
          throw new Error(body.error ?? "Error desconocido");
        }
        const json: ApiResponse = await res.json();
        setData(json.rows);
        setTotalSessions(json.totalSessions);
      } catch (e) {
        setError(e instanceof Error ? e.message : "Error al buscar");
        setData([]);
        setTotalSessions(0);
      } finally {
        setLoading(false);
      }
    },
    [],
  );

  const buscar = async () => {
    const params = buildFilterParams();
    if (!params) return;
    setCurrentParams(params);
    setPagination((prev) => ({ ...prev, pageIndex: 0 }));
    setSearched(true);
    setExpandedSessions(new Set());
    await fetchPage(params, 0, pagination.pageSize);
  };

  useEffect(() => {
    if (!currentParams || !searched) return;
    const params = new URLSearchParams(currentParams);
    fetchPage(params, pagination.pageIndex, pagination.pageSize);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pagination.pageIndex, pagination.pageSize]);

  const exportarTodo = async () => {
    const params = buildFilterParams();
    if (!params) return;
    setExporting(true);
    try {
      params.set("export", "true");
      const res = await fetch(`${BASE_PATH}/api/preinscripciones?${params}`);
      if (!res.ok) throw new Error("Error al exportar");
      const { rows }: { rows: Fila[] } = await res.json();
      if (rows.length === 0) return;
      const [, periodo] = selectedPeriodo.split("|");
      downloadExcel(rows, `preinscripciones_${periodo}`);
    } finally {
      setExporting(false);
    }
  };

  const exportarSesion = async (numeroSesion: string) => {
    const params = buildFilterParams();
    if (!params) return;
    params.set("export_sesion", numeroSesion);
    const res = await fetch(`${BASE_PATH}/api/preinscripciones?${params}`);
    if (!res.ok) return;
    const { rows }: { rows: Fila[] } = await res.json();
    if (rows.length === 0) return;
    downloadExcel(rows, `sesion_${numeroSesion}`);
  };

  // Group flat rows by numero_sesion into session-level rows
  const groupedData = useMemo<SessionRow[]>(() => {
    if (data.length === 0) return [];
    const groups = new Map<string, Fila[]>();
    for (const row of data) {
      const key = String(row.numero_sesion ?? "");
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key)!.push(row);
    }
    return Array.from(groups.values()).map((rows) => {
      const first = rows[0];
      const userKeys = Object.keys(first).filter(
        (k) =>
          !(SESSION_COLUMNS as readonly string[]).includes(k) &&
          !EXCLUDED_USER_COLUMNS.has(k.toLowerCase()),
      );
      return {
        anio_sesion: first.anio_sesion,
        numero_sesion: first.numero_sesion,
        nombre_curso: first.nombre_curso,
        periodo: first.periodo,
        modalidad_formacion: first.modalidad_formacion,
        centro_formacion: first.centro_formacion,
        turno: first.turno,
        userRows: rows.map((r) => {
          const out: Fila = {};
          for (const k of userKeys) out[k] = r[k];
          return out;
        }),
      };
    });
  }, [data]);

  const userColumnKeys = useMemo(() => {
    if (data.length === 0) return [];
    return Object.keys(data[0]).filter(
      (k) =>
        !(SESSION_COLUMNS as readonly string[]).includes(k) &&
        !EXCLUDED_USER_COLUMNS.has(k.toLowerCase()),
    );
  }, [data]);

  const columnHelper = createColumnHelper<SessionRow>();
  const columns = useMemo(
    () => [
      columnHelper.accessor("anio_sesion", {
        header: "Año",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.accessor("numero_sesion", {
        header: "Nº Sesión",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.accessor("nombre_curso", {
        header: "Curso",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.accessor("periodo", {
        header: "Período",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.accessor("modalidad_formacion", {
        header: "Modalidad",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.accessor("centro_formacion", {
        header: "Centro",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.accessor("turno", {
        header: "Turno",
        cell: (info) => String(info.getValue() ?? ""),
      }),
      columnHelper.display({
        id: "_count",
        header: "Inscritos",
        cell: ({ row }) => (
          <span className="rounded-full bg-zinc-200 px-2 py-0.5 text-xs font-medium text-zinc-700 dark:bg-zinc-700 dark:text-zinc-300">
            {row.original.userRows.length}
          </span>
        ),
      }),
    ],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [],
  );

  const toggleSession = useCallback((sessionId: string) => {
    setExpandedSessions((prev) => {
      const next = new Set(prev);
      if (next.has(sessionId)) next.delete(sessionId);
      else next.add(sessionId);
      return next;
    });
  }, []);

  const table = useReactTable({
    data: groupedData,
    columns,
    pageCount: Math.ceil(totalSessions / pagination.pageSize),
    state: { pagination },
    onPaginationChange: setPagination,
    getCoreRowModel: getCoreRowModel(),
    manualPagination: true,
  });

  const todosSeleccionados =
    centros.length > 0 && selectedCentros.length === centros.length;
  const todasAreasSeleccionadas =
    areas.length > 0 && selectedAreas.length === areas.length;

  return (
    <div className="flex flex-col gap-6 w-full">
      {/* ── Filtros ─────────────────────────────────────────────────── */}
      <div className="rounded-xl border border-zinc-200 bg-white p-6 shadow-sm dark:border-zinc-800 dark:bg-zinc-900">
        <h2 className="mb-5 text-sm font-semibold uppercase tracking-wider text-zinc-500 dark:text-zinc-400">
          Filtros
        </h2>

        <div className="grid grid-cols-1 gap-6 sm:grid-cols-2 lg:grid-cols-3">
          {/* Período */}
          <div className="flex flex-col gap-1.5">
            <label
              htmlFor="periodo"
              className="text-sm font-medium text-zinc-700 dark:text-zinc-300"
            >
              Año / Período
            </label>
            <select
              id="periodo"
              value={selectedPeriodo}
              onChange={(e) => setSelectedPeriodo(e.target.value)}
              className="rounded-lg border border-zinc-300 bg-white px-3 py-2 text-sm text-zinc-900 shadow-sm transition focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/30 dark:border-zinc-700 dark:bg-zinc-800 dark:text-zinc-100"
            >
              {periodos.map((p) => (
                <option
                  key={`${p.anio_sesion}|${p.periodo}`}
                  value={`${p.anio_sesion}|${p.periodo}`}
                >
                  {p.anio_sesion} — {p.periodo}
                </option>
              ))}
            </select>
          </div>

          {/* Modalidad */}
          <div className="flex flex-col gap-1.5">
            <span className="text-sm font-medium text-zinc-700 dark:text-zinc-300">
              Modalidad
            </span>
            <div className="flex flex-wrap gap-x-4 gap-y-1">
              <label className="flex items-center gap-1.5 text-sm text-zinc-700 dark:text-zinc-300 cursor-pointer">
                <input
                  type="radio"
                  name="modalidad"
                  checked={selectedModalidad === ""}
                  onChange={() => setSelectedModalidad("")}
                  className="accent-blue-600"
                />
                Todos
              </label>
              {modalidades.map((m) => (
                <label
                  key={m}
                  className="flex items-center gap-1.5 text-sm text-zinc-700 dark:text-zinc-300 cursor-pointer"
                >
                  <input
                    type="radio"
                    name="modalidad"
                    checked={selectedModalidad === m}
                    onChange={() => setSelectedModalidad(m)}
                    className="accent-blue-600"
                  />
                  {m}
                </label>
              ))}
            </div>
          </div>

          {/* Turno */}
          <div className="flex flex-col gap-1.5">
            <span className="text-sm font-medium text-zinc-700 dark:text-zinc-300">
              Turno
            </span>
            <div className="flex flex-wrap gap-x-4 gap-y-1">
              <label className="flex items-center gap-1.5 text-sm text-zinc-700 dark:text-zinc-300 cursor-pointer">
                <input
                  type="radio"
                  name="turno"
                  checked={selectedTurno === ""}
                  onChange={() => setSelectedTurno("")}
                  className="accent-blue-600"
                />
                Todos
              </label>
              {turnos.map((t) => (
                <label
                  key={t}
                  className="flex items-center gap-1.5 text-sm text-zinc-700 dark:text-zinc-300 cursor-pointer"
                >
                  <input
                    type="radio"
                    name="turno"
                    checked={selectedTurno === t}
                    onChange={() => setSelectedTurno(t)}
                    className="accent-blue-600"
                  />
                  {t}
                </label>
              ))}
            </div>
          </div>

          {/* Centros de formación */}
          <div className="flex flex-col gap-1.5">
            <div className="flex items-center justify-between">
              <span className="text-sm font-medium text-zinc-700 dark:text-zinc-300">
                Centro de formación
              </span>
              <button
                type="button"
                onClick={toggleTodos}
                className="text-xs text-blue-600 hover:underline dark:text-blue-400"
              >
                {todosSeleccionados
                  ? "Deseleccionar todos"
                  : "Seleccionar todos"}
              </button>
            </div>
            <div className="max-h-40 overflow-y-auto rounded-lg border border-zinc-200 bg-zinc-50 p-2 dark:border-zinc-700 dark:bg-zinc-800">
              {centros.length === 0 ? (
                <p className="py-2 text-center text-xs text-zinc-400">
                  Cargando…
                </p>
              ) : (
                centros.map((c) => (
                  <label
                    key={c.centro_formacion}
                    className="flex cursor-pointer items-center gap-2 rounded px-2 py-1.5 text-sm text-zinc-800 hover:bg-zinc-100 dark:text-zinc-200 dark:hover:bg-zinc-700"
                  >
                    <input
                      type="checkbox"
                      checked={selectedCentros.includes(c.centro_formacion)}
                      onChange={() => toggleCentro(c.centro_formacion)}
                      className="accent-blue-600"
                    />
                    {c.centro_formacion}
                  </label>
                ))
              )}
            </div>
            <p className="text-xs text-zinc-400">
              {selectedCentros.length} de {centros.length} seleccionados
            </p>
          </div>

          {/* Área de formación */}
          <div className="flex flex-col gap-1.5">
            <div className="flex items-center justify-between">
              <span className="text-sm font-medium text-zinc-700 dark:text-zinc-300">
                Área de formación
              </span>
              <button
                type="button"
                onClick={toggleTodasLasAreas}
                className="text-xs text-blue-600 hover:underline dark:text-blue-400"
              >
                {todasAreasSeleccionadas
                  ? "Deseleccionar todas"
                  : "Seleccionar todas"}
              </button>
            </div>
            <div className="max-h-40 overflow-y-auto rounded-lg border border-zinc-200 bg-zinc-50 p-2 dark:border-zinc-700 dark:bg-zinc-800">
              {areas.length === 0 ? (
                <p className="py-2 text-center text-xs text-zinc-400">
                  Cargando…
                </p>
              ) : (
                areas.map((a) => (
                  <label
                    key={a.area_nombre}
                    className="flex cursor-pointer items-center gap-2 rounded px-2 py-1.5 text-sm text-zinc-800 hover:bg-zinc-100 dark:text-zinc-200 dark:hover:bg-zinc-700"
                  >
                    <input
                      type="checkbox"
                      checked={selectedAreas.includes(a.area_nombre)}
                      onChange={() => toggleArea(a.area_nombre)}
                      className="accent-blue-600"
                    />
                    {a.area_nombre}
                  </label>
                ))
              )}
            </div>
            <p className="text-xs text-zinc-400">
              {selectedAreas.length} de {areas.length} seleccionadas
            </p>
          </div>

          {/* Buscar por nombre de curso */}
          <div className="flex flex-col gap-1.5 sm:col-span-2 lg:col-span-2">
            <label
              htmlFor="nombreCurso"
              className="text-sm font-medium text-zinc-700 dark:text-zinc-300"
            >
              Buscar curso
            </label>
            <input
              id="nombreCurso"
              type="text"
              placeholder="Escriba el nombre del curso…"
              value={nombreCurso}
              onChange={(e) => setNombreCurso(e.target.value)}
              className="rounded-lg border border-zinc-300 bg-white px-3 py-2 text-sm text-zinc-900 shadow-sm transition focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/30 dark:border-zinc-700 dark:bg-zinc-800 dark:text-zinc-100"
            />
          </div>
        </div>

        <div className="mt-6 flex items-center justify-end gap-3">
          {searched && (
            <button
              type="button"
              onClick={exportarTodo}
              disabled={exporting || loading}
              className="inline-flex items-center gap-2 rounded-lg border border-zinc-300 bg-white px-4 py-2 text-sm font-medium text-zinc-700 shadow-sm transition hover:bg-zinc-50 focus:outline-none focus:ring-2 focus:ring-blue-500/50 disabled:cursor-not-allowed disabled:opacity-50 dark:border-zinc-700 dark:bg-zinc-800 dark:text-zinc-300 dark:hover:bg-zinc-700"
            >
              <ArrowDownTrayIcon className="h-4 w-4" />
              {exporting ? "Exportando…" : "Exportar todo a Excel"}
            </button>
          )}
          <button
            type="button"
            onClick={buscar}
            disabled={loading || !selectedPeriodo}
            className="inline-flex items-center gap-2 rounded-lg bg-blue-600 px-5 py-2 text-sm font-semibold text-white shadow-sm transition hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500/50 disabled:cursor-not-allowed disabled:opacity-50"
          >
            {loading ? (
              <>
                <svg
                  className="h-4 w-4 animate-spin"
                  fill="none"
                  viewBox="0 0 24 24"
                >
                  <circle
                    className="opacity-25"
                    cx="12"
                    cy="12"
                    r="10"
                    stroke="currentColor"
                    strokeWidth="4"
                  />
                  <path
                    className="opacity-75"
                    fill="currentColor"
                    d="M4 12a8 8 0 018-8v8H4z"
                  />
                </svg>
                Buscando…
              </>
            ) : (
              <>
                <MagnifyingGlassIcon className="h-4 w-4" />
                Buscar
              </>
            )}
          </button>
        </div>
      </div>

      {/* ── Resultados ──────────────────────────────────────────────── */}
      {searched && (
        <div className="rounded-xl border border-zinc-200 bg-white shadow-sm dark:border-zinc-800 dark:bg-zinc-900">
          {error ? (
            <div className="p-6 text-sm text-red-600 dark:text-red-400">
              Error: {error}
            </div>
          ) : data.length === 0 && !loading ? (
            <div className="flex flex-col items-center gap-2 py-16 text-zinc-400">
              <XCircleIcon className="h-10 w-10" />
              <p className="text-sm">
                No se encontraron preinscripciones no matriculadas.
              </p>
            </div>
          ) : (
            <Table
              table={table}
              loading={loading}
              totalCount={totalSessions}
              totalLabel={`sesion${totalSessions !== 1 ? "es" : ""} en total`}
              pageSizeLabel="Sesiones:"
              pageSizeOptions={PAGE_SIZE_OPTIONS}
              expandedRows={expandedSessions}
              getRowKey={(row) => String(row.numero_sesion)}
              onToggleRow={toggleSession}
              renderExpandedRow={(session, sessionKey) => (
                <div className="px-6 py-3">
                  <div className="mb-2 flex items-center justify-between">
                    <span className="text-xs font-medium text-zinc-500 dark:text-zinc-400">
                      {session.userRows.length} inscrito
                      {session.userRows.length !== 1 ? "s" : ""}
                    </span>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        exportarSesion(sessionKey);
                      }}
                      className="inline-flex items-center gap-1.5 rounded border border-zinc-300 bg-white px-3 py-1 text-xs font-medium text-zinc-600 transition hover:bg-zinc-50 dark:border-zinc-600 dark:bg-zinc-700 dark:text-zinc-300 dark:hover:bg-zinc-600"
                    >
                      <ArrowDownTrayIcon className="h-3.5 w-3.5" />
                      Exportar sesión {sessionKey}
                    </button>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-sm">
                      <thead>
                        <tr className="border-b border-zinc-200 dark:border-zinc-700">
                          {userColumnKeys.map((col) => (
                            <th
                              key={col}
                              className="whitespace-nowrap px-3 py-2 text-left text-xs font-semibold uppercase tracking-wider text-zinc-500 dark:text-zinc-400"
                            >
                              {col}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-zinc-100 dark:divide-zinc-700">
                        {session.userRows.map((u, i) => (
                          <tr
                            key={i}
                            className="hover:bg-zinc-100 dark:hover:bg-zinc-700/40"
                          >
                            {userColumnKeys.map((col) => (
                              <td
                                key={col}
                                className="whitespace-nowrap px-3 py-2 text-zinc-700 dark:text-zinc-300"
                              >
                                {u[col] == null ? (
                                  <span className="text-zinc-400">—</span>
                                ) : (
                                  String(u[col])
                                )}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            />
          )}
        </div>
      )}
    </div>
  );
}
