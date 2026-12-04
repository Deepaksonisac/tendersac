import { config as loadEnv } from "dotenv";

loadEnv({ path: [".env.development.local", ".env"] });

import express from "express";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createApp } from "./app";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const app = createApp();
const port = Number(process.env.PORT || 3000);

if (process.env.NODE_ENV !== "production") {
  const { createServer: createViteServer } = await import("vite");
  const vite = await createViteServer({ configFile: path.join(root, "vite.config.ts"), server: { middlewareMode: true } });
  app.use(vite.middlewares);
  app.use(async (req, res, next) => {
    try {
      const html = await vite.transformIndexHtml(req.originalUrl, await readFile(path.join(root, "client", "index.html"), "utf8"));
      res.status(200).type("html").send(html);
    } catch (error) {
      next(error);
    }
  });
} else {
  app.use(express.static(path.join(root, "client", "dist")));
}

app.listen(port, "127.0.0.1", () => console.log(`SAC India ERP listening on http://localhost:${port}`));
