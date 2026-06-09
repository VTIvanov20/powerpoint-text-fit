import * as React from "react";
import { createRoot } from "react-dom/client";
import {
  FluentProvider,
  webLightTheme,
} from "@fluentui/react-components";

import App from "./components/App";
import "./taskpane.css";

Office.onReady(() => {
  const container = document.getElementById("container");

  if (!container) {
    throw new Error("Could not find #container.");
  }

  createRoot(container).render(
    <FluentProvider theme={webLightTheme}>
      <App />
    </FluentProvider>
  );
});