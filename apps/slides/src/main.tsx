import { createRoot } from "react-dom/client";
import "@office/ui";
import "./slides.css";
import { App } from "./App";

createRoot(document.getElementById("root")!).render(<App />);
