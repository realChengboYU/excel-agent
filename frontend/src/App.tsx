import DataGrid from "./components/DataGrid";
import ChatPanel from "./components/ChatPanel";

export default function App() {
  return (
    <div className="app-shell">
      <main className="app-main">
        <DataGrid />
      </main>
      <aside className="app-chat">
        <ChatPanel />
      </aside>
    </div>
  );
}
