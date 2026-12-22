import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// Tauri expects a fixed port and no clearing of the terminal.
export default defineConfig({
  plugins: [react()],
  clearScreen: false,
  server: { port: 1422, strictPort: true },
  envPrefix: ["VITE_", "TAURI_"],
  build: { target: "es2022", outDir: "dist" },
  // The BetterOffice engine starts its own module workers and WASM; let Vite emit them as-is.
  optimizeDeps: { exclude: ["@betteroffice/pptx", "@betteroffice/pptx-react", "@betteroffice/fonts", "@betteroffice/fonts-latin"] },
  worker: { format: "es" },
});
