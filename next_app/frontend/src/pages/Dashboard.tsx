import { RefreshCcw, Search } from "lucide-react";
import { useEffect, useState } from "react";
import { api, type RecordMap } from "../lib/api";
import { DataTable } from "../components/DataTable";
import { PageHeader } from "../components/PageHeader";

type Health = {
  backend: string;
  connection: string;
  repo: RecordMap;
};

export function Dashboard() {
  const [health, setHealth] = useState<Health | null>(null);
  const [query, setQuery] = useState("");
  const [results, setResults] = useState<RecordMap[]>([]);

  async function refresh() {
    setHealth(await api.health());
    if (query.trim()) setResults(await api.search(query));
  }

  useEffect(() => {
    refresh().catch(console.error);
  }, []);

  async function runSearch(event: React.FormEvent) {
    event.preventDefault();
    setResults(await api.search(query));
  }

  return (
    <>
      <PageHeader
        title="Operations Dashboard"
        subtitle="Search, inspect live data, and move into the main ERP workflows."
        actions={
          <button className="icon-button" onClick={refresh} type="button" title="Refresh">
            <RefreshCcw size={18} />
          </button>
        }
      />
      <section className="metrics-row">
        <div className="metric">
          <span>Backend</span>
          <strong>{String(health?.backend ?? "Loading")}</strong>
        </div>
        <div className="metric wide">
          <span>Connection</span>
          <strong>{String(health?.connection ?? "")}</strong>
        </div>
      </section>
      <form className="search-bar" onSubmit={runSearch}>
        <Search size={18} />
        <input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Search parts, assemblies, products, live orders, documents" />
        <button type="submit">Search</button>
      </form>
      <DataTable rows={results} columns={["Type", "Sheet", "Key", "Title", "Context", "UpdatedOn"]} />
    </>
  );
}
