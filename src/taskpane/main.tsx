import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import App from "./App";

function renderApp() {
  const rootEl = document.getElementById("root");
  if (!rootEl) return;

  createRoot(rootEl).render(
    <StrictMode>
      <FluentProvider theme={webLightTheme}>
        <App />
      </FluentProvider>
    </StrictMode>
  );
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    renderApp();
  });
} else {
  renderApp();
}
