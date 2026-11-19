import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { powerpointHost } from "./powerpoint-agent";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";

/* global document, Office, module, require, HTMLElement */

let isPowerPoint = false;

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

/* Render application after Office initializes */
Office.onReady(({ host }) => {
  isPowerPoint = host === Office.HostType.PowerPoint;
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <App title={isPowerPoint ? "PowerPoint agent" : "Word agent"} host={isPowerPoint ? powerpointHost : undefined} />
    </FluentProvider>
  );
});

if ((module as any).hot) {
  (module as any).hot.accept("./components/App", () => {
    const NextApp = require("./components/App").default;
    root?.render(NextApp);
  });
}
