import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
export default defineConfig({ base: process.env.BUILD_TARGET === "android" ? "./" : "/serial-manager/", plugins: [react()] });
