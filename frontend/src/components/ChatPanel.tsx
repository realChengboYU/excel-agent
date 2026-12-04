import { useEffect, useMemo, useRef } from "react";
import {
  useStreamRuntime,
  useLangChainToolCalls,
} from "@assistant-ui/react-langchain";
import {
  AssistantRuntimeProvider,
  ThreadPrimitive,
  MessagePrimitive,
  MessagePartPrimitive,
  ComposerPrimitive,
} from "@assistant-ui/react";

import { useTable } from "../store";
import type { AgentAction, Row } from "../lib/table";

/** Map a LangChain/agent tool call (name + args) to a table AgentAction. */
function normalizeToolCall(name: string, args: Record<string, unknown>): AgentAction | null {
  if (name === "edit_cell" && typeof args.row_id === "string") {
    return {
      type: "edit_cell",
      rowId: args.row_id,
      column: String(args.column ?? ""),
      value: args.value,
    };
  }
  if (name === "add_row" && args.row && typeof args.row === "object") {
    return { type: "add_row", row: args.row as Record<string, unknown> };
  }
  if (name === "delete_row" && typeof args.row_id === "string") {
    return { type: "delete_row", rowId: args.row_id };
  }
  if (name === "sort" && typeof args.column === "string") {
    return {
      type: "sort",
      column: args.column,
      direction: args.direction === "desc" ? "desc" : "asc",
    };
  }
  if (name === "filter" && typeof args.column === "string") {
    return { type: "filter", column: args.column, value: args.value };
  }
  return null;
}

/** Subscribe to the agent's tool calls and apply them to the table. */
function ApplyToolCalls() {
  const toolCalls = useLangChainToolCalls();
  const { applyActions } = useTable();
  const appliedIds = useRef<Set<string | undefined>>(new Set());

  useEffect(() => {
    const actions: AgentAction[] = [];
    for (const tc of toolCalls) {
      const id = (tc as { id?: string }).id;
      if (appliedIds.current.has(id)) continue;
      appliedIds.current.add(id);
      const action = normalizeToolCall(tc.name, tc.args);
      if (action) actions.push(action);
    }
    if (actions.length > 0) {
      const res = applyActions(actions);
      // eslint-disable-next-line no-console
      console.log(`[agent] applied ${res.applied} / skipped ${res.skipped} actions`);
    }
  }, [toolCalls, applyActions]);

  return null;
}

function Message() {
  return (
    <MessagePrimitive.Root className="chat-message">
      <MessagePrimitive.Parts className="chat-message-content">
        <MessagePrimitive.PartByIndex>
          <MessagePartPrimitive.InProgress />
          <MessagePartPrimitive.Text />
        </MessagePrimitive.PartByIndex>
      </MessagePrimitive.Parts>
    </MessagePrimitive.Root>
  );
}

export default function ChatPanel() {
  const { state } = useTable();

  const runtime = useStreamRuntime({
    assistantId: "agent",
    // Absolute same-origin URL: the browser calls /agent/* which the Vite dev
    // proxy rewrites to the LangGraph server (http://127.0.0.1:2024).
    apiUrl: `${window.location.origin}/agent`,
  });

  // Table snapshot sent to the agent via `runConfig.custom` -> `config.configurable.table`.
  const snapshot = useMemo(
    () => ({
      columns: state.columns.map((c) => c.key),
      rows: state.allRows,
      total_rows: state.allRows.length,
    }),
    [state]
  );

  const onSend = () => {
    runtime.thread.composer.setRunConfig({ custom: { table: snapshot } });
    runtime.thread.composer.send();
  };

  return (
    <AssistantRuntimeProvider runtime={runtime}>
      <ApplyToolCalls />
      <ThreadPrimitive.Root className="chat-root">
        <ThreadPrimitive.Viewport className="chat-viewport">
          <ThreadPrimitive.Messages className="chat-messages">
            <Message />
          </ThreadPrimitive.Messages>
          <ThreadPrimitive.ScrollToBottom />
        </ThreadPrimitive.Viewport>
        <ComposerPrimitive.Root className="chat-composer">
          <ComposerPrimitive.Input className="chat-input" placeholder="让 AI 修改表格，例如：把张三的评分改成 100" autoFocus />
          <button type="button" className="chat-send" onClick={onSend}>
            发送
          </button>
        </ComposerPrimitive.Root>
      </ThreadPrimitive.Root>
      <div className="chat-hint">
        {state.allRows.length} 行 · {state.columns.length} 列
      </div>
    </AssistantRuntimeProvider>
  );
}
