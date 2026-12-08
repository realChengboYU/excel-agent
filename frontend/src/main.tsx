import { StrictMode } from "react";
import { createRoot } from "react-dom/client";

import App from "./App";
import { WorkbookProvider } from "./workbookStore";
import "./style.css";

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <WorkbookProvider>
      <App />
    </WorkbookProvider>
  </StrictMode>
);
