import { useState } from "react";
import ExcelWorkbook from "./components/ExcelWorkbook";
import Toolbar from "./components/Toolbar";
import ValidationReportModal from "./components/ValidationReport";
import ChatPanel from "./components/ChatPanel";
import { useWorkbook } from "./workbookStore";
import type { ValidationReport } from "./lib/fileIo";

export default function App() {
  const { model, setModel, handleRef, univerApi, setUniverApi } = useWorkbook();
  const [report, setReport] = useState<ValidationReport | null>(null);

  return (
    <div className="app-shell">
      <main className="app-main">
        <Toolbar
          model={model}
          univerRef={handleRef}
          univerApi={univerApi}
          onImport={setReport}
        />
        <ExcelWorkbook
          ref={handleRef}
          model={model}
          onModelChange={setModel}
          onReady={setUniverApi}
        />
      </main>
      <aside className="app-chat">
        <ChatPanel />
      </aside>
      {report ? (
        <ValidationReportModal report={report} onClose={() => setReport(null)} />
      ) : null}
    </div>
  );
}
