import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { powerpointHost } from "./powerpoint-agent";
import { createOutlookHost } from "./outlook-agent";
import { type AgentHost } from "./office-agent";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";

/* global document, Office, module, require, HTMLElement */

let agentHost: AgentHost | undefined;

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

function renderApp(Component = App) {
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <Component title={`${agentHost?.name ?? "Word"} agent`} host={agentHost} />
    </FluentProvider>
  );
}

Office.onReady(({ host }) => {
  if (host === Office.HostType.PowerPoint) agentHost = powerpointHost;
  if (host === Office.HostType.Outlook) {
    const mode = new URLSearchParams(window.location.search).get("officeMode");
    agentHost = createOutlookHost(mode === "read" || mode === "compose" ? mode : undefined);
  }
  renderApp();
});

if ((module as any).hot) {
  (module as any).hot.accept("./components/App", () => renderApp(require("./components/App").default));
}
