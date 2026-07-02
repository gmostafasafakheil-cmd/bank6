import React from "react";
import { createRoot } from "react-dom/client";
import App from "../src/original/App";

const rootElement = document.getElementById("root");

if (!rootElement) {
  throw new Error("Offline root element not found");
}

createRoot(rootElement).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);
