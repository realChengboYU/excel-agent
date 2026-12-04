import { StrictMode } from "react";
import { createRoot } from "react-dom/client";

import App from "./App";
import { TableProvider } from "./store";
import "./style.css";

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <TableProvider>
      <App />
    </TableProvider>
  </StrictMode>
);
