const BASE = "/api";

export interface BackendAction {
  type: string;
  row_id?: string | null;
  column?: string | null;
  value?: unknown;
  direction?: string | null;
  row?: Record<string, unknown> | null;
}

export interface AgentResponse {
  text: string;
  actions: BackendAction[];
}

export interface AgentRequestPayload {
  message: string;
  columns: string[];
  sample_rows: Record<string, unknown>[];
  total_rows: number;
}

export async function health(): Promise<{ ok: boolean; model: string }> {
  const res = await fetch(`${BASE}/health`);
  if (!res.ok) throw new Error(`health failed: ${res.status}`);
  return res.json();
}

export async function postAgent(payload: AgentRequestPayload): Promise<AgentResponse> {
  const res = await fetch(`${BASE}/agent`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(`agent failed: ${res.status}`);
  return res.json();
}
