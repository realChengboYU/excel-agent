import { useEffect, useMemo, useRef, useState } from "react";
import { useStreamRuntime, useLangChainToolCalls } from "@assistant-ui/react-langchain";
import {
  AssistantRuntimeProvider,
  ThreadPrimitive,
  MessagePrimitive,
  ComposerPrimitive,
  groupPartByType,
} from "@assistant-ui/react";
import { MarkdownTextPrimitive } from "@assistant-ui/react-markdown";

import { useTable } from "../store";
import type { AgentAction } from "../lib/table";

/* ------------------------------------------------------------------ */
/* Map the agent's tool calls to table actions and apply them.         */
/* ------------------------------------------------------------------ */
function normalizeToolCall(name: string, args: Record<string, unknown>): AgentAction | null {
  if (name === "edit_cell" && typeof args.row_id === "string") {
    return { type: "edit_cell", rowId: args.row_id, column: String(args.column ?? ""), value: args.value };
  }
  if (name === "add_row" && args.row && typeof args.row === "object") {
    return { type: "add_row", row: args.row as Record<string, unknown> };
  }
  if (name === "delete_row" && typeof args.row_id === "string") {
    return { type: "delete_row", rowId: args.row_id };
  }
  if (name === "sort" && typeof args.column === "string") {
    return { type: "sort", column: args.column, direction: args.direction === "desc" ? "desc" : "asc" };
  }
  if (name === "filter" && typeof args.column === "string") {
    return { type: "filter", column: args.column, value: args.value };
  }
  return null;
}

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
    if (actions.length > 0) applyActions(actions);
  }, [toolCalls, applyActions]);

  return null;
}

/* ------------------------------------------------------------------ */
/* Tool-call rendering                                                 */
/* ------------------------------------------------------------------ */
function iconFor(toolName: string): string {
  switch (toolName) {
    case "edit_cell": return "✎";
    case "add_row": return "＋";
    case "delete_row": return "🗑";
    case "sort": return "↕";
    case "filter": return "◐";
    default: return "⚙";
  }
}

function describeTool(toolName: string, args: Record<string, unknown>) {
  switch (toolName) {
    case "edit_cell": return { title: "编辑单元格", detail: `行 ${String(args.row_id ?? "")} 的 ${String(args.column ?? "")} → ${String(args.value ?? "")}` };
    case "add_row": return { title: "新增一行", detail: args.row ? JSON.stringify(args.row) : "" };
    case "delete_row": return { title: "删除行", detail: `行 ${String(args.row_id ?? "")}` };
    case "sort": return { title: "排序", detail: `${String(args.column ?? "")} ${args.direction === "desc" ? "降序" : "升序"}` };
    case "filter": return { title: "筛选", detail: `${String(args.column ?? "")} = ${String(args.value ?? "")}` };
    default: return { title: toolName, detail: JSON.stringify(args) };
  }
}

function statusLabel(status: string): { text: string; dot: string } {
  if (status === "complete") return { text: "完成", dot: "" };
  if (status === "incomplete") return { text: "进行中", dot: "pulse" };
  if (status === "requiresAction") return { text: "需要确认", dot: "warn" };
  return { text: "运行中", dot: "pulse" };
}

function ToolCallCard({ part }: { part: any }) {
  const toolName = part.toolName ?? "";
  const args = (part.args ?? {}) as Record<string, unknown>;
  const status: string = part.status ?? "running";
  const { title, detail } = describeTool(toolName, args);
  const s = statusLabel(status);
  return (
    <div className={`aui-tool aui-tool--${status}`}>
      <div className="aui-tool-icon">{iconFor(toolName)}</div>
      <div className="aui-tool-body">
        <div className="aui-tool-title">{title}</div>
        {detail ? <div className="aui-tool-detail">{detail}</div> : null}
      </div>
      <div className="aui-tool-status">
        <span className={`aui-dot ${s.dot}`} />
        {s.text}
      </div>
    </div>
  );
}

function ReasoningText({ part }: { part: any }) {
  return <div className="aui-reasoning-text">{part.text}</div>;
}

function ThoughtSection({ children }: { children: React.ReactNode }) {
  const [open, setOpen] = useState(false);
  return (
    <div className="aui-thought">
      <button type="button" className="aui-thought-trigger" onClick={() => setOpen((o) => !o)} aria-expanded={open}>
        <span className={`aui-thought-chevron ${open ? "open" : ""}`}>▸</span>
        <span className="aui-thought-label">思考过程</span>
        <span className="aui-thought-count" />
      </button>
      {open ? <div className="aui-thought-body">{children}</div> : null}
    </div>
  );
}

function LoadingDots() {
  return (
    <div className="aui-loading" aria-label="正在生成">
      <span /><span /><span />
    </div>
  );
}

/* Group reasoning + tool-calls under one collapsible "thought" section. */
const groupBy = groupPartByType({
  reasoning: ["group-thought", "group-reasoning"],
  "tool-call": ["group-thought", "group-tool"],
});

function MessageBody() {
  return (
    <MessagePrimitive.GroupedParts groupBy={groupBy}>
      {({ part, children }) => {
        switch (part.type) {
          case "group-thought":
            return <ThoughtSection>{children}</ThoughtSection>;
          case "group-reasoning":
            return <div className="aui-reasoning-block">{children}</div>;
          case "group-tool":
            return <div className="aui-tool-stack">{children}</div>;
          case "text":
            return <MarkdownTextPrimitive className="aui-md" />;
          case "reasoning":
            return <ReasoningText part={part} />;
          case "tool-call":
            return part.toolUI ?? <ToolCallCard part={part} />;
          case "indicator":
            return <LoadingDots />;
          default:
            return null;
        }
      }}
    </MessagePrimitive.GroupedParts>
  );
}

function Message() {
  return (
    <MessagePrimitive.Root className="aui-message">
      <MessagePrimitive.If user>
        <div className="aui-message-user">
          <MessageBody />
        </div>
      </MessagePrimitive.If>
      <MessagePrimitive.If assistant>
        <div className="aui-message-assistant">
          <MessageBody />
        </div>
      </MessagePrimitive.If>
    </MessagePrimitive.Root>
  );
}

function EmptyState() {
  return (
    <div className="aui-empty">
      <div className="aui-empty-logo">◔</div>
      <div className="aui-empty-title">让 AI 帮你改表格</div>
      <div className="aui-empty-sub">例如：「把苹果的价格改成 6.5」「按年龄降序排序」</div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* The chat runtime provider + composer                                */
/* ------------------------------------------------------------------ */
export default function ChatPanel() {
  const { state } = useTable();
  const runtime = useStreamRuntime({
    assistantId: "agent",
    apiUrl: `${window.location.origin}/agent`,
  });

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
      <div className="aui-root">
        <header className="aui-header">
          <div className="aui-header-title">智能体助手</div>
          <div className={`aui-header-status ${runtime.thread.isRunning ? "running" : ""}`}>
            <span className="aui-dot" />
            {runtime.thread.isRunning ? "思考中" : "在线"}
          </div>
        </header>

        <ThreadPrimitive.Root className="aui-thread">
          <ThreadPrimitive.Viewport className="aui-viewport">
            <ThreadPrimitive.Empty>
              <EmptyState />
            </ThreadPrimitive.Empty>
            <div className="aui-messages">
              <ThreadPrimitive.Messages>
                {() => <Message />}
              </ThreadPrimitive.Messages>
            </div>
            <ThreadPrimitive.ScrollToBottom className="aui-scrollbtn">
              ↓
            </ThreadPrimitive.ScrollToBottom>
          </ThreadPrimitive.Viewport>

          <ComposerPrimitive.Root className="aui-composer">
            <ComposerPrimitive.Input
              className="aui-input"
              placeholder="告诉智能体你想怎么改表格…"
            />
            <button type="button" className="aui-send" onClick={onSend}>
              ➤
            </button>
          </ComposerPrimitive.Root>
        </ThreadPrimitive.Root>
      </div>
    </AssistantRuntimeProvider>
  );
}
