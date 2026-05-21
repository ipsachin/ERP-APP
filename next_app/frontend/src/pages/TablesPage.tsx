import { RefreshCcw } from "lucide-react";
import { useEffect, useState } from "react";
import { DataTable } from "../components/DataTable";
import { DetailPanel } from "../components/DetailPanel";
import { PageHeader } from "../components/PageHeader";
import { api, type RecordMap } from "../lib/api";

const sheets = [
  "Parts",
  "Modules",
  "Tasks",
  "Components",
  "Documents",
  "Products",
  "ProductModules",
  "Projects",
  "ProjectTasks",
  "WorkOrders",
  "CompletedJobs",
];

// Operational bridge over the legacy sheet/table model. This is useful for
// parity checks and admin inspection, but typed workflow pages should replace it
// for day-to-day user journeys.
export function TablesPage() {
  const [sheet, setSheet] = useState("Parts");
  const [rows, setRows] = useState<RecordMap[]>([]);
  const [selected, setSelected] = useState<RecordMap | null>(null);

  async function refresh(nextSheet = sheet) {
    const loaded = await api.listTable(nextSheet);
    setRows(loaded);
    setSelected(null);
  }

  useEffect(() => {
    refresh(sheet).catch(console.error);
  }, [sheet]);

  const columns = Object.keys(rows[0] || {}).slice(0, 8);

  return (
    <>
      <PageHeader
        title="Data Tables"
        subtitle="Generic access to the existing workbook/PostgreSQL table surface."
        actions={
          <button className="icon-button" onClick={() => refresh()} type="button" title="Refresh">
            <RefreshCcw size={18} />
          </button>
        }
      />
      <div className="tabs">
        {sheets.map((name) => (
          <button key={name} className={sheet === name ? "tab active" : "tab"} onClick={() => setSheet(name)} type="button">
            {name}
          </button>
        ))}
      </div>
      <div className="split-view">
        <DataTable rows={rows} columns={columns.length ? columns : [""]} onSelect={setSelected} />
        <DetailPanel title={sheet} row={selected} />
      </div>
    </>
  );
}
