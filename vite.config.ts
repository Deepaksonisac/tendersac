import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import path from "node:path";

export default defineConfig({
  root: path.resolve("client"),
  plugins: [react(), tailwindcss()],
  server: {
    host: "0.0.0.0",
    allowedHosts: ["sb-30mzy9ea4jal.vercel.run", "workspace-d47mn6dv-fd1c16e3fc0dc95f.v0.build", "workspace-dmtncdbv-481a2e8d35c600aa.v0.build"],
  },
  build: {
    outDir: "dist",
    emptyOutDir: true,
  },
});
