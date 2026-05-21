import { RefreshCcw, Search } from "lucide-react";
import { useEffect, useMemo, useState } from "react";
import { DataTable } from "../components/DataTable";
import { DetailPanel } from "../components/DetailPanel";
import { PageHeader } from "../components/PageHeader";
import type { RecordMap } from "../lib/api";

type ResourcePageProps = {
  title: string;
  subtitle: string;
  columns: string[];
  loader: (search?: string) => Promise<RecordMap[]>;
};

// Reusable list/detail page for workflows that already expose a simple list API.
// As a workflow matures, keep this page shape but move domain-specific actions
// into dedicated components instead of bloating this generic bridge.
export function ResourcePage({ title, subtitle, columns, loader }: ResourcePageProps) {
  const [rows, setRows] = useState<RecordMap[]>([]);
  const [selected, setSelected] = useState<RecordMap | null>(null);
  const [search, setSearch] = useState("");
  const [busy, setBusy] = useState(false);

  async function refresh(nextSearch = search) {
    setBusy(true);
    try {
      const loaded = await loader(nextSearch);
      setRows(loaded);
      if (selected) {
        const firstColumn = columns[0];
        const replacement = loaded.find((row) => row[firstColumn] === selected[firstColumn]);
        setSelected(replacement || null);
      }
    } finally {
      setBusy(false);
    }
  }

  useEffect(() => {
    refresh("").catch(console.error);
  }, []);

  const detailTitle = useMemo(() => {
    if (!selected) return "Details";
    return String(selected[columns[1]] || selected[columns[0]] || "Details");
  }, [selected, columns]);

  return (
    <>
      <PageHeader
        title={title}
        subtitle={subtitle}
        actions={
          <button className="icon-button" onClick={() => refresh()} type="button" title="Refresh">
            <RefreshCcw size={18} />
          </button>
        }
      />
      <form
        className="search-bar compact"
        onSubmit={(event) => {
          event.preventDefault();
          refresh(search).catch(console.error);
        }}
      >
        <Search size={18} />
        <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder={`Search ${title.toLowerCase()}`} />
        <button type="submit">{busy ? "Loading" : "Search"}</button>
      </form>
      <div className="split-view">
        <DataTable rows={rows} columns={columns} onSelect={setSelected} />
        <DetailPanel title={detailTitle} row={selected} />
      </div>
    </>
  );
}
