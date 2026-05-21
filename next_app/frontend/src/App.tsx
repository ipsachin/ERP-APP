import { useState } from "react";
import { Shell } from "./components/Shell";
import { api } from "./lib/api";
import type { SectionId } from "./lib/types";
import { Dashboard } from "./pages/Dashboard";
import { ResourcePage } from "./pages/ResourcePage";
import { TablesPage } from "./pages/TablesPage";

export function App() {
  const [active, setActive] = useState<SectionId>("dashboard");

  // Route selection stays intentionally lightweight until the app needs URL
  // routing. This keeps early workflow migration fast without locking in a
  // navigation library before the screen model settles.
  return (
    <Shell active={active} onNavigate={setActive}>
      {active === "dashboard" && <Dashboard />}
      {active === "parts" && (
        <ResourcePage
          title="Parts"
          subtitle="Part master, purchasing hints, stock-on-hand, supplier and lead-time data."
          columns={["component_id", "component_name", "part_number", "qty", "soh_qty", "preferred_supplier", "lead_time_days"]}
          loader={api.listParts}
        />
      )}
      {active === "modules" && (
        <ResourcePage
          title="Assemblies"
          subtitle="Reusable modules with task, BOM and document records."
          columns={["module_code", "module_name", "quote_ref", "status", "estimated_hours", "stock_on_hand", "updated_on"]}
          loader={api.listModules}
        />
      )}
      {active === "products" && (
        <ResourcePage
          title="Products"
          subtitle="Product definitions, module chains, direct parts, documents and job-card templates."
          columns={["product_code", "product_name", "quote_ref", "revision", "status", "updated_on"]}
          loader={api.listProducts}
        />
      )}
      {active === "projects" && (
        <ResourcePage
          title="Live Orders"
          subtitle="Active project/order planning, scheduling, task execution and job-card tracking."
          columns={["project_code", "project_name", "quote_ref", "client_name", "status", "due_date", "updated_on"]}
          loader={api.listProjects}
        />
      )}
      {active === "jobcards" && (
        <ResourcePage
          title="Job Cards"
          subtitle="Work orders across products and live orders."
          columns={["WorkOrderID", "WorkOrderName", "OwnerType", "OwnerCode", "Stage", "Owner", "DueDate", "Status"]}
          loader={() => api.listTable("WorkOrders")}
        />
      )}
      {active === "scheduler" && (
        <ResourcePage
          title="Scheduler"
          subtitle="Department workload and task blockers. This view starts from project task data."
          columns={["ProjectTaskID", "ProjectCode", "ModuleCode", "TaskName", "Department", "Stage", "Status", "AssignedTo"]}
          loader={() => api.listTable("ProjectTasks")}
        />
      )}
      {active === "tables" && <TablesPage />}
    </Shell>
  );
}
