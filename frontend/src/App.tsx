import ExcelWorkbook from "./components/ExcelWorkbook";
import ChatPanel from "./components/ChatPanel";
import { useWorkbook } from "./workbookStore";

export default function App() {
  const { model, setModel, handleRef } = useWorkbook();
  return (
    <div className="app-shell">
      <main className="app-main">
        <ExcelWorkbook ref={handleRef} model={model} onModelChange={setModel} />
      </main>
      <aside className="app-chat">
        <ChatPanel />
      </aside>
    </div>
  );
}
