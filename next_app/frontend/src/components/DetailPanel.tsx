import type { RecordMap } from "../lib/api";

type DetailPanelProps = {
  title: string;
  row: RecordMap | null;
};

// Generic record inspector used while typed detail forms are being built.
// Replace this per workflow when edits need validation or richer controls.
export function DetailPanel({ title, row }: DetailPanelProps) {
  return (
    <section className="detail-panel">
      <header>
        <h2>{title}</h2>
      </header>
      {!row ? (
        <p className="muted">Select a record to inspect it.</p>
      ) : (
        <dl>
          {Object.entries(row).map(([key, value]) => (
            <div key={key}>
              <dt>{key}</dt>
              <dd>{String(value ?? "")}</dd>
            </div>
          ))}
        </dl>
      )}
    </section>
  );
}
