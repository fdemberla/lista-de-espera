"use client";

import { Fragment, type ReactNode } from "react";
import { flexRender, type Table as ReactTable } from "@tanstack/react-table";
import {
  ChevronDownIcon,
  ChevronLeftIcon,
  ChevronRightIcon,
  ChevronDoubleLeftIcon,
  ChevronDoubleRightIcon,
} from "@heroicons/react/20/solid";

const DEFAULT_PAGE_SIZES = [10, 25, 50, 100];

interface TableProps<T> {
  table: ReactTable<T>;
  loading?: boolean;
  totalCount: number;
  totalLabel?: string;
  pageSizeLabel?: string;
  pageSizeOptions?: number[];
  expandedRows?: Set<string>;
  getRowKey: (row: T) => string;
  onToggleRow?: (key: string) => void;
  renderExpandedRow?: (row: T, key: string) => ReactNode;
}

export default function Table<T>({
  table,
  loading = false,
  totalCount,
  totalLabel = "registros",
  pageSizeLabel = "Por p\u00e1gina:",
  pageSizeOptions = DEFAULT_PAGE_SIZES,
  expandedRows,
  getRowKey,
  onToggleRow,
  renderExpandedRow,
}: TableProps<T>) {
  const { pageIndex, pageSize } = table.getState().pagination;
  const pageCount = table.getPageCount();
  const columnCount = table.getAllColumns().length;
  const isExpandable = !!expandedRows && !!onToggleRow;

  return (
    <>
      {/* Header bar */}
      <div className="flex items-center justify-between border-b border-zinc-200 px-6 py-3 dark:border-zinc-800">
        <span className="text-sm text-zinc-500 dark:text-zinc-400">
          {totalCount} {totalLabel}
          {loading && " \u00b7 cargando\u2026"}
        </span>
        <div className="flex items-center gap-2">
          <label
            htmlFor="pageSize"
            className="text-xs text-zinc-500 dark:text-zinc-400"
          >
            {pageSizeLabel}
          </label>
          <select
            id="pageSize"
            value={pageSize}
            onChange={(e) =>
              table.setPagination({
                pageIndex: 0,
                pageSize: Number(e.target.value),
              })
            }
            className="rounded border border-zinc-300 bg-white px-2 py-1 text-xs text-zinc-700 dark:border-zinc-700 dark:bg-zinc-800 dark:text-zinc-300"
          >
            {pageSizeOptions.map((s) => (
              <option key={s} value={s}>
                {s}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Table */}
      <div className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead>
            {table.getHeaderGroups().map((hg) => (
              <tr
                key={hg.id}
                className="border-b border-zinc-100 bg-zinc-50 dark:border-zinc-800 dark:bg-zinc-800/60"
              >
                {isExpandable && (
                  <th
                    className="whitespace-nowrap px-4 py-3 text-left text-xs font-semibold uppercase tracking-wider text-zinc-500 dark:text-zinc-400"
                    style={{ width: 40 }}
                  />
                )}
                {hg.headers.map((header) => (
                  <th
                    key={header.id}
                    className="whitespace-nowrap px-4 py-3 text-left text-xs font-semibold uppercase tracking-wider text-zinc-500 dark:text-zinc-400"
                  >
                    {flexRender(
                      header.column.columnDef.header,
                      header.getContext(),
                    )}
                  </th>
                ))}
              </tr>
            ))}
          </thead>
          <tbody className="divide-y divide-zinc-100 dark:divide-zinc-800">
            {table.getRowModel().rows.map((row) => {
              const key = getRowKey(row.original);
              const isExpanded = expandedRows?.has(key) ?? false;
              return (
                <Fragment key={key}>
                  <tr
                    className={
                      onToggleRow
                        ? "cursor-pointer hover:bg-zinc-50 dark:hover:bg-zinc-800/40"
                        : "hover:bg-zinc-50 dark:hover:bg-zinc-800/40"
                    }
                    onClick={
                      onToggleRow ? () => onToggleRow(key) : undefined
                    }
                  >
                    {isExpandable && (
                      <td className="whitespace-nowrap px-4 py-3 text-zinc-800 dark:text-zinc-200">
                        <span className="px-1 text-zinc-500 dark:text-zinc-400">
                          {isExpanded ? (
                            <ChevronDownIcon className="h-4 w-4" />
                          ) : (
                            <ChevronRightIcon className="h-4 w-4" />
                          )}
                        </span>
                      </td>
                    )}
                    {row.getVisibleCells().map((cell) => (
                      <td
                        key={cell.id}
                        className="whitespace-nowrap px-4 py-3 text-zinc-800 dark:text-zinc-200"
                      >
                        {flexRender(
                          cell.column.columnDef.cell,
                          cell.getContext(),
                        )}
                      </td>
                    ))}
                  </tr>
                  {isExpanded && renderExpandedRow && (
                    <tr>
                      <td
                        colSpan={columnCount + (isExpandable ? 1 : 0)}
                        className="bg-zinc-50 p-0 dark:bg-zinc-800/30"
                      >
                        {renderExpandedRow(row.original, key)}
                      </td>
                    </tr>
                  )}
                </Fragment>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* Pagination */}
      {pageCount > 1 && (
        <div className="flex items-center justify-between border-t border-zinc-200 px-6 py-3 dark:border-zinc-800">
          <span className="text-xs text-zinc-500 dark:text-zinc-400">
            P\u00e1gina {pageIndex + 1} de {pageCount}
          </span>
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => table.firstPage()}
              disabled={!table.getCanPreviousPage()}
              className="rounded p-1 text-zinc-600 hover:bg-zinc-100 disabled:opacity-40 dark:text-zinc-400 dark:hover:bg-zinc-800"
              aria-label="Primera página"
            >
              <ChevronDoubleLeftIcon className="h-4 w-4" />
            </button>
            <button
              type="button"
              onClick={() => table.previousPage()}
              disabled={!table.getCanPreviousPage()}
              className="inline-flex items-center gap-1 rounded px-2 py-1 text-xs text-zinc-600 hover:bg-zinc-100 disabled:opacity-40 dark:text-zinc-400 dark:hover:bg-zinc-800"
            >
              <ChevronLeftIcon className="h-3.5 w-3.5" />
              Anterior
            </button>
            <button
              type="button"
              onClick={() => table.nextPage()}
              disabled={!table.getCanNextPage()}
              className="inline-flex items-center gap-1 rounded px-2 py-1 text-xs text-zinc-600 hover:bg-zinc-100 disabled:opacity-40 dark:text-zinc-400 dark:hover:bg-zinc-800"
            >
              Siguiente
              <ChevronRightIcon className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={() => table.lastPage()}
              disabled={!table.getCanNextPage()}
              className="rounded p-1 text-zinc-600 hover:bg-zinc-100 disabled:opacity-40 dark:text-zinc-400 dark:hover:bg-zinc-800"
              aria-label="Última página"
            >
              <ChevronDoubleRightIcon className="h-4 w-4" />
            </button>
          </div>
        </div>
      )}
    </>
  );
}
