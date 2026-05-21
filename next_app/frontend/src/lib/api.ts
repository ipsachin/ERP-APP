export type ApiEnvelope<T> = {
  ok: boolean;
  data: T;
};

export type RecordMap = Record<string, string | number | boolean | null | undefined>;

const API_BASE = import.meta.env.VITE_API_BASE_URL || "http://127.0.0.1:8000";

// Keep all browser-to-backend traffic behind this client. React screens should
// depend on workflow functions here, not scattered fetch calls.
async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const response = await fetch(`${API_BASE}${path}`, {
    headers: { "Content-Type": "application/json", ...(init?.headers || {}) },
    ...init,
  });
  if (!response.ok) {
    const detail = await response.text();
    throw new Error(detail || `Request failed: ${response.status}`);
  }
  const payload = (await response.json()) as ApiEnvelope<T>;
  return payload.data;
}

export const api = {
  health: () => request<{ backend: string; connection: string; repo: RecordMap }>("/api/health"),
  search: (query: string) => request<RecordMap[]>(`/api/tools/search?query=${encodeURIComponent(query)}`),
  listParts: (search = "") => request<RecordMap[]>(`/api/parts?search=${encodeURIComponent(search)}`),
  listModules: (search = "") => request<RecordMap[]>(`/api/modules?search=${encodeURIComponent(search)}`),
  listProducts: (search = "") => request<RecordMap[]>(`/api/products?search=${encodeURIComponent(search)}`),
  listProjects: (search = "") => request<RecordMap[]>(`/api/projects?search=${encodeURIComponent(search)}`),
  getModule: (code: string) => request<RecordMap>(`/api/modules/${encodeURIComponent(code)}`),
  getProduct: (code: string) => request<RecordMap>(`/api/products/${encodeURIComponent(code)}`),
  getProject: (code: string) => request<RecordMap>(`/api/projects/${encodeURIComponent(code)}`),
  listTable: (sheet: string) => request<RecordMap[]>(`/api/tables/${encodeURIComponent(sheet)}`),
};
