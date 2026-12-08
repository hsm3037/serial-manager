import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

export default defineConfig({
  // GitHub Pages project site: /serial-manager/
  base: "/serial-manager/",
  plugins: [react()]
});