import { StrictMode } from "react";
import { createRoot } from "react-dom/client";

import App from "./App";
import { TableProvider } from "./store";
import { WorkbookProvider } from "./workbookStore";
import "@univerjs/preset-sheets-core/lib/index.css";
import "./style.css";

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <TableProvider>
      <WorkbookProvider>
        <App />
      </WorkbookProvider>
    </TableProvider>
  </StrictMode>
);
