import { z } from "zod";
import type { LibSQLDatabase } from "drizzle-orm/libsql";
import type * as schema from "./schema";

export { z };
export type Ctx = {
  db<T extends DatabaseSchema = DatabaseSchema>(): LibSQLDatabase<T>;
  invalidateQueries(): void;
  blobs: { put(key: string, data: Uint8Array, options?: { contentType?: string }): Promise<void>; getUrl(key: string): Promise<string>; delete(key: string): Promise<void> };
  inference: { complete(prompt: string, options: { schema: unknown }): Promise<any> };
};
export function defineAction<T extends { request: z.ZodType; response: z.ZodType; handler: (ctx: Ctx, args: any) => any }>(action: T) { return action; }
export type ActionsModule = Record<string, ReturnType<typeof defineAction>>;
export type DatabaseSchema = typeof schema;
