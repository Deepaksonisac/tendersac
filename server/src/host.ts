import { config as loadEnv } from "dotenv";

loadEnv({ path: [".env.development.local", ".env"] });
import express from "express";
import pg from "pg";
import { drizzle } from "drizzle-orm/node-postgres";
import { mkdir, readFile, writeFile, unlink } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import * as schema from "./schema";
import { Actions } from "./actions";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const databaseUrl = process.env.DATABASE_URL;
if (!databaseUrl) throw new Error("DATABASE_URL is not set. Connect the Neon integration so its Postgres connection string is available.");
const pool = new pg.Pool({ connectionString: databaseUrl });
const db = drizzle(pool, { schema });
const blobRoot = path.join(root, "data", "blobs");
await mkdir(blobRoot, { recursive: true });
const app = express();
app.use(express.json({ limit: "30mb" }));
app.get("/api/health", async (_req, res) => {
  try {
    await pool.query("SELECT 1");
    res.json({ ok: true, database: "neon" });
  } catch {
    res.status(503).json({ ok: false, error: "Database unavailable" });
  }
});
app.post("/actions", async (req, res) => {
  const { action, args } = req.body ?? {};
  const definition = Actions[action as keyof typeof Actions];
  if (!definition) { res.status(404).json({ error: "Unknown action" }); return; }
  try {
    const parsed = definition.request.parse(args ?? {});
    const ctx = {
      db: () => db,
      invalidateQueries: () => undefined,
      blobs: {
        put: async (key: string, data: Uint8Array) => { await writeFile(path.join(blobRoot, path.basename(key)), data); },
        getUrl: async (key: string) => `/blobs/${encodeURIComponent(path.basename(key))}`,
        delete: async (key: string) => { await unlink(path.join(blobRoot, path.basename(key))).catch(() => undefined); },
      },
      inference: { complete: async (prompt: string) => {
        const apiKey = process.env.AI_API_KEY;
        if (!apiKey) throw new Error("AI is not configured. Set AI_API_KEY and AI_MODEL in .env.");
        const endpoint = process.env.AI_BASE_URL || "https://api.openai.com/v1/chat/completions";
        const result = await fetch(endpoint, { method: "POST", headers: { authorization: `Bearer ${apiKey}`, "content-type": "application/json" }, body: JSON.stringify({ model: process.env.AI_MODEL || "gpt-4o-mini", messages: [{ role: "user", content: prompt }], response_format: { type: "json_object" } }) });
        if (!result.ok) throw new Error(`AI provider error ${result.status}: ${await result.text()}`);
        const data = await result.json() as any;
        return data.choices?.[0]?.message?.content ?? "";
      } },
    };
    const result = await definition.handler(ctx as any, parsed);
    res.json({ data: result });
  } catch (error) {
    const message = error instanceof Error ? error.message : "Request failed";
    res.status(message.includes("AI_API_KEY") ? 503 : 400).json({ error: message });
  }
});
app.get("/blobs/:name", async (req, res) => { try { res.sendFile(path.join(blobRoot, path.basename(req.params.name))); } catch { res.sendStatus(404); } });
if (process.env.NODE_ENV !== "production") {
  const { createServer: createViteServer } = await import("vite");
  const vite = await createViteServer({ configFile: path.join(root, "vite.config.ts"), server: { middlewareMode: true } });
  app.use(vite.middlewares);
  app.use(async (req, res, next) => { try { const html = await vite.transformIndexHtml(req.originalUrl, await readFile(path.join(root, "client", "index.html"), "utf8")); res.status(200).type("html").send(html); } catch (e) { next(e); } });
} else app.use(express.static(path.join(root, "client", "dist")));
app.listen(Number(process.env.PORT || 3000), "127.0.0.1", () => console.log(`SAC India ERP listening on http://localhost:${process.env.PORT || 3000}`));
