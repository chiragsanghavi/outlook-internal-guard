import { lazy, StrictMode, Suspense } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, Spinner, webLightTheme } from "@fluentui/react-components";
import App from "./App";

const ReplyInternally = lazy(() => import("./ReplyInternally"));

function renderApp() {
  const rootEl = document.getElementById("root");
  if (!rootEl) return;
  const params = new URLSearchParams(window.location.search);

  createRoot(rootEl).render(
    <StrictMode>
      <FluentProvider theme={webLightTheme}>
        {params.get("mode") === "reply" ? (
          <Suspense fallback={<Spinner label="Loading Reply Internally…" />}>
            <ReplyInternally openOnLaunch={params.get("start") === "auto"} />
          </Suspense>
        ) : (
          <App />
        )}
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
