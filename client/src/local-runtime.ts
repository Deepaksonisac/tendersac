import { QueryClient } from "@tanstack/react-query";

export const spaceQueryClient = new QueryClient();
export async function fileToBase64(file: File) {
  const dataBase64 = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error);
    reader.onload = () => resolve(String(reader.result).split(",", 2)[1] ?? "");
    reader.readAsDataURL(file);
  });
  return { dataBase64, mimeType: file.type || "application/octet-stream" };
}

type Client<T> = { [K in keyof T]: T[K] extends { handler: (...args: any[]) => any } ? (args: Parameters<T[K]["handler"]>[1]) => Promise<Awaited<ReturnType<T[K]["handler"]>>> : never };
export function createActionClient<T>(): Client<T> {
  return new Proxy({}, { get: (_target, action: string) => async (args: unknown = {}) => {
    const response = await fetch("/actions", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ action, args }) });
    const body = await response.json();
    if (!response.ok) throw new Error(body.error ?? `Action failed (${response.status})`);
    return body.data;
  } }) as Client<T>;
}
export function actionFields<T>(): Record<keyof T, any> { return new Proxy({}, { get: () => new Proxy({}, { get: () => ({}) }) }) as Record<keyof T, any>; }
export type ApiRequest = unknown;
export type ApiResponse<T, K extends string> = T extends Record<K, (...args: any[]) => Promise<infer R>> ? R : any;
