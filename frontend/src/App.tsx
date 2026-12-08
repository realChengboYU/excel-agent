import { useCallback, useState, type MouseEvent as ReactMouseEvent } from "react";
import ExcelWorkbook from "./components/ExcelWorkbook";
import Toolbar from "./components/Toolbar";
import ValidationReportModal from "./components/ValidationReport";
import ChatPanel from "./components/ChatPanel";
import { useWorkbook } from "./workbookStore";
import type { ValidationReport } from "./lib/fileIo";

const CHAT_MIN = 300;
const CHAT_MAX = 780;
const CHAT_DEFAULT = 420;

export default function App() {
  const { model, setModel, handleRef, setSelection } = useWorkbook();
  const [report, setReport] = useState<ValidationReport | null>(null);
  const [chatW, setChatW] = useState(CHAT_DEFAULT);

  const startResize = useCallback((e: ReactMouseEvent) => {
    e.preventDefault();
    const startX = e.clientX;
    const startW = chatW;
    const onMove = (ev: MouseEvent) => {
      const w = startW + (startX - ev.clientX);
      setChatW(Math.min(CHAT_MAX, Math.max(CHAT_MIN, w)));
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
    };
    document.body.style.cursor = "col-resize";
    document.body.style.userSelect = "none";
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  }, [chatW]);

  return (
    <div className="app-shell">
      <main className="app-main">
        <Toolbar
          model={model}
          gridRef={handleRef}
          onImport={setReport}
        />
        <ExcelWorkbook
          ref={handleRef}
          model={model}
          onModelChange={setModel}
          onSelectionChange={setSelection}
        />
      </main>
      <div
        className="app-resizer"
        role="separator"
        aria-orientation="vertical"
        title="拖动调整聊天框宽度"
        onMouseDown={startResize}
      >
        <div className="app-resizer-grip" />
      </div>
      <aside className="app-chat" style={{ width: chatW }}>
        <ChatPanel />
      </aside>
      {report ? (
        <ValidationReportModal report={report} onClose={() => setReport(null)} />
      ) : null}
    </div>
  );
}
