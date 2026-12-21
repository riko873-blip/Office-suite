import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// Tauri expects a fixed port in dev and serves dist/ in release builds.
export default defineConfig({
  plugins: [react()],
  clearScreen: false,
  server: { port: 1422, strictPort: true },
  build: { target: "es2022", outDir: "dist" },
});
