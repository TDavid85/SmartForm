import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

/**
 * Produces ONE self-contained IIFE bundle (React 18 + KendoReact included) plus one CSS file:
 *   dist/smartform.js   -> window.SmartForm
 *   dist/smartform.css
 * The SPFx 1.4.1 host web part (SharePoint Server SE / 2019) loads them at runtime, so the
 * old SPFx toolchain (TypeScript 2.4, React 15, webpack 3) never has to compile modern code.
 */
export default defineConfig(({ command }) => ({
  plugins: [react()],
  define: command === "build" ? { "process.env.NODE_ENV": JSON.stringify("production") } : {},
  build: {
    target: "es2017",
    cssCodeSplit: false,
    sourcemap: false,
    lib: {
      entry: "src/index.tsx",
      name: "SmartForm",
      formats: ["iife"],
      fileName: () => "smartform.js",
      cssFileName: "smartform"
    }
  }
}));
