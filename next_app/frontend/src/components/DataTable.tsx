import type { RecordMap } from "../lib/api";

type DataTableProps = {
  rows: RecordMap[];
  columns: string[];
  emptyText?: string;
  onSelect?: (row: RecordMap) => void;
};

// Shared table primitive for bridge screens. Keep it presentation-only; sorting,
// pagination, and mutations should be driven by page/API workflow logic.
export function DataTable({ rows, columns, emptyText = "No records found.", onSelect }: DataTableProps) {
  return (
    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            {columns.map((column) => (
              <th key={column}>{column}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.length === 0 ? (
            <tr>
              <td className="empty-cell" colSpan={columns.length}>
                {emptyText}
              </td>
            </tr>
          ) : (
            rows.map((row, index) => (
              <tr key={index} onClick={() => onSelect?.(row)}>
                {columns.map((column) => (
                  <td key={column}>{String(row[column] ?? "")}</td>
                ))}
              </tr>
            ))
          )}
        </tbody>
      </table>
    </div>
  );
}
