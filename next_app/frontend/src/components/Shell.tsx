import {
  Boxes,
  CalendarDays,
  ClipboardCheck,
  Factory,
  Gauge,
  LayoutDashboard,
  PackageSearch,
  TableProperties,
} from "lucide-react";
import type { NavItem, SectionId } from "../lib/types";

const nav: NavItem[] = [
  { id: "dashboard", label: "Dashboard", icon: LayoutDashboard },
  { id: "parts", label: "Parts", icon: PackageSearch },
  { id: "modules", label: "Assemblies", icon: Factory },
  { id: "products", label: "Products", icon: Boxes },
  { id: "projects", label: "Live Orders", icon: Gauge },
  { id: "jobcards", label: "Job Cards", icon: ClipboardCheck },
  { id: "scheduler", label: "Scheduler", icon: CalendarDays },
  { id: "tables", label: "Tables", icon: TableProperties },
];

// The shell owns global navigation only. Workflow state belongs in pages so
// dense ERP screens can evolve independently.
type ShellProps = {
  active: SectionId;
  onNavigate: (section: SectionId) => void;
  children: React.ReactNode;
};

export function Shell({ active, onNavigate, children }: ShellProps) {
  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">L</div>
          <div>
            <strong>Liquimech</strong>
            <span>ERP Suite</span>
          </div>
        </div>
        <nav className="nav-list">
          {nav.map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.id}
                className={active === item.id ? "nav-item active" : "nav-item"}
                onClick={() => onNavigate(item.id)}
                type="button"
              >
                <Icon size={18} />
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>
      </aside>
      <main className="workspace">{children}</main>
    </div>
  );
}
