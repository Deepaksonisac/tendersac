import express, { type Express } from "express";
import pg from "pg";
import { drizzle } from "drizzle-orm/node-postgres";
import { del, head, put } from "@vercel/blob";
import * as schema from "./schema";
import { Actions } from "./actions";

function requireEnv(name: string): string {
  const value = process.env[name];
  if (!value) throw new Error(`${name} is not set. Connect the Neon integration so its Postgres connection string is available.`);
  return value;
}

async function requestInference(prompt: string): Promise<string> {
  const apiKey = process.env.AI_API_KEY;
  if (!apiKey) throw new Error("AI is not configured. Set AI_API_KEY and AI_MODEL in .env.");
  const endpoint = process.env.AI_BASE_URL || "https://api.openai.com/v1/chat/completions";
  const result = await fetch(endpoint, {
    method: "POST",
    headers: { authorization: `Bearer ${apiKey}`, "content-type": "application/json" },
    body: JSON.stringify({ model: process.env.AI_MODEL || "gpt-4o-mini", messages: [{ role: "user", content: prompt }], response_format: { type: "json_object" } }),
  });
  if (!result.ok) throw new Error(`AI provider error ${result.status}: ${await result.text()}`);
  const data = (await result.json()) as { choices?: { message?: { content?: string } }[] };
  return data.choices?.[0]?.message?.content ?? "";
}

export function createApp(): Express {
  const pool = new pg.Pool({ connectionString: requireEnv("DATABASE_URL") });
  const db = drizzle(pool, { schema });

  const blobs = {
    put: async (key: string, data: Uint8Array, options?: { contentType?: string }) => {
      await put(key, Buffer.from(data), { access: "public", contentType: options?.contentType, addRandomSuffix: false });
    },
    getUrl: async (key: string) => (await head(key)).url,
    delete: async (key: string) => {
      await del(key).catch(() => undefined);
    },
  };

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
    if (!definition) {
      res.status(404).json({ error: "Unknown action" });
      return;
    }
    try {
      const parsed = definition.request.parse(args ?? {});
      const ctx = {
        db: () => db,
        invalidateQueries: () => undefined,
        blobs,
        inference: { complete: requestInference },
      };
      const result = await definition.handler(ctx as any, parsed);
      res.json({ data: result });
    } catch (error) {
      const message = error instanceof Error ? error.message : "Request failed";
      res.status(message.includes("AI_API_KEY") ? 503 : 400).json({ error: message });
    }
  });

  return app;
}
