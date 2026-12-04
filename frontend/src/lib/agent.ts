import { postAgent, type AgentRequestPayload, type BackendAction } from "./api";
import type { AgentAction, Row } from "./table";

const SAMPLE_LIMIT = 20;

export function buildAgentRequest(
  message: string,
  rows: Row[],
  columnKeys: string[]
): AgentRequestPayload {
  return {
    message,
    columns: columnKeys,
    sample_rows: rows.slice(0, SAMPLE_LIMIT),
    total_rows: rows.length,
  };
}

/** Map a backend action (snake_case) to the frontend action shape (camelCase). */
function normalizeAction(action: BackendAction): AgentAction | null {
  switch (action.type) {
    case "edit_cell":
      return {
        type: "edit_cell",
        rowId: action.row_id ?? "",
        column: action.column ?? "",
        value: action.value,
      };
    case "add_row":
      return { type: "add_row", row: action.row ?? {} };
    case "delete_row":
      return { type: "delete_row", rowId: action.row_id ?? "" };
    case "sort":
      return {
        type: "sort",
        column: action.column ?? "",
        direction: (action.direction as "asc" | "desc") ?? "asc",
      };
    case "filter":
      return { type: "filter", column: action.column ?? "", value: action.value };
    default:
      return null;
  }
}

export async function sendAgentMessage(
  message: string,
  rows: Row[],
  columnKeys: string[]
): Promise<{ text: string; actions: AgentAction[] }> {
  const response = await postAgent(buildAgentRequest(message, rows, columnKeys));
  const actions = response.actions
    .map(normalizeAction)
    .filter((a): a is AgentAction => a !== null);
  return { text: response.text, actions };
}
