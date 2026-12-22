import { createRoot } from "react-dom/client";
import "@office/ui";
import { initFormulas } from "@office/formula";
import wasmUrl from "@office/formula/pkg/calc_bg.wasm?url";
import { App } from "./ui/App";
import "./ui/app.css";

// The formula engine must be loaded before any workbook opens.
initFormulas(wasmUrl)
  .catch((e) => console.error("Formula engine failed to load", e))
  .finally(() => createRoot(document.getElementById("root")!).render(<App />));
