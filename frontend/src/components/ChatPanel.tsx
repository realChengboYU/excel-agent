import { useEffect, useMemo, useRef, useState, useCallback } from "react";
import { useStreamRuntime, useLangChainToolCalls } from "@assistant-ui/react-langchain";
import {
  AssistantRuntimeProvider,
  ThreadPrimitive,
  MessagePrimitive,
  ComposerPrimitive,
  groupPartByType,
  useAuiState,
} from "@assistant-ui/react";
import { MarkdownTextPrimitive } from "@assistant-ui/react-markdown";

import { useWorkbook } from "../workbookStore";
import { applyAgentActions, type AgentAction, type WorkbookModel } from "../lib/workbookModel";
import { diffSheets, type DiffEntry } from "../lib/diff";
import { buildAgentSnapshot, normalizeAgentAction } from "../lib/agent";

/* ------------------------------------------------------------------ */
/* Map the agent's tool calls to model actions and apply them.         */
/* ------------------------------------------------------------------ */
function ApplyToolCalls() {
  const toolCalls = useLangChainToolCalls();
  const { model, handleRef } = useWorkbook();
  const appliedIds = useRef<Set<string | undefined>>(new Set());
  const [pending, setPending] = useState<{ model: WorkbookModel; diff: DiffEntry[] } | null>(null);

  useEffect(() => {
    const actions: AgentAction[] = [];
    for (const tc of toolCalls) {
      const id = (tc as { id?: string }).id;
      if (appliedIds.current.has(id)) continue;
      appliedIds.current.add(id);
      const action = normalizeAgentAction(tc.name, tc.args as Record<string, unknown>);
      if (action) actions.push(action);
    }
    if (actions.length > 0) {
      const before = JSON.parse(JSON.stringify(model)) as WorkbookModel;
      const result = JSON.parse(JSON.stringify(model)) as WorkbookModel;
      const r = applyAgentActions(result, actions);
      if (r.applied > 0) {
        setPending({ model: result, diff: diffSheets(before.sheets, result.sheets) });
      }
    }
  }, [toolCalls, model]);

  const confirm = useCallback(() => {
    if (pending) {
      handleRef.current?.applyModel(pending.model);
      setPending(null);
    }
  }, [pending, handleRef]);

  if (!pending) return null;
  return (
    <div className="aui-diff-confirm">
      <div className="aui-diff-title">智能体建议修改 {pending.diff.length} 处</div>
      <div className="aui-diff-list">
        {pending.diff.slice(0, 12).map((d, i) => (
          <div key={i} className="aui-diff-row">
            <span className="aui-diff-cell">{d.sheet}!{d.a1}</span>
            <span className="aui-diff-old">{String(d.before)}</span>
            <span className="aui-diff-arrow">→</span>
            <span className="aui-diff-new">{String(d.after)}</span>
          </div>
        ))}
        {pending.diff.length > 12 && <div className="aui-diff-more">… 另有 {pending.diff.length - 12} 处</div>}
      </div>
      <div className="aui-diff-actions">
        <button type="button" className="btn-primary" onClick={confirm}>应用</button>
        <button type="button" className="btn-ghost" onClick={() => setPending(null)}>取消</button>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Tool-call rendering                                                 */
/* ------------------------------------------------------------------ */
function iconFor(toolName: string): string {
  switch (toolName) {
    case "edit_cell": return "✎";
    case "add_row": return "＋";
    case "delete_row": return "🗑";
    case "sort_range": return "↕";
    case "filter": return "◐";
    default: return "⚙";
  }
}

function describeTool(toolName: string, args: Record<string, unknown>) {
  switch (toolName) {
    case "edit_cell": return { title: "编辑单元格", detail: `单元格 ${String(args.cell ?? "")} → ${String(args.value ?? "")}（sheet ${String(args.sheet ?? "")}）` };
    case "add_row": return { title: "新增一行", detail: `在行 ${String(args.at ?? "")} 后插入 ${Array.isArray(args.values) ? JSON.stringify(args.values) : ""}` };
    case "delete_row": return { title: "删除行", detail: `第 ${String(args.row ?? "")} 行（sheet ${String(args.sheet ?? "")}）` };
    case "sort_range": return { title: "排序", detail: `${String(args.range ?? "")} 按 ${String(args.column ?? "")} ${args.direction === "desc" ? "降序" : "升序"}` };
    case "filter": return { title: "筛选", detail: `${String(args.range ?? "")} ${String(args.column ?? "")} = ${String(args.value ?? "")}` };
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
          <div className="aui-avatar">◔</div>
          <div className="aui-message-assistant-body">
            <MessageBody />
          </div>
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

function HeaderStatus() {
  const isRunning = useAuiState((s) => s.thread.isRunning);
  return (
    <div className={`aui-header-status ${isRunning ? "running" : ""}`}>
      <span className="aui-dot" />
      {isRunning ? "思考中" : "在线"}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* The chat runtime provider + composer                                */
/* ------------------------------------------------------------------ */
export default function ChatPanel() {
  const { model } = useWorkbook();
  const runtime = useStreamRuntime({
    assistantId: "agent",
    apiUrl: `${window.location.origin}/agent`,
  });

  const snapshot = useMemo(() => buildAgentSnapshot(model), [model]);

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
          <HeaderStatus />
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
