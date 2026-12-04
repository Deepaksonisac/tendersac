import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import path from "node:path";

export default defineConfig({
  root: path.resolve("client"),
  plugins: [react(), tailwindcss()],
  server: {
    host: "0.0.0.0",
    allowedHosts: ["sb-30mzy9ea4jal.vercel.run"],
  },
  build: {
    outDir: "dist",
    emptyOutDir: true,
  },
});
