import type { LucideIcon } from "lucide-react";

export type SectionId =
  | "dashboard"
  | "parts"
  | "modules"
  | "products"
  | "projects"
  | "jobcards"
  | "scheduler"
  | "tables";

export type NavItem = {
  id: SectionId;
  label: string;
  icon: LucideIcon;
};

