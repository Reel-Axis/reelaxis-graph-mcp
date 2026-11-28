import { config } from "./config";
import { getGraphAccessToken } from "./entra";

export class GraphError extends Error {
  constructor(public status: number, public code: string, message: string, public requestId?: string) {
    super(message);
  }
}

export type GraphRequest = {
  method?: "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
  /** Path relative to the version root, starting with "/", e.g. "/me/messages". May include a query string. */
  path: string;
  query?: Record<string, string | number | boolean | undefined>;
  body?: unknown;
  headers?: Record<string, string>;
  version?: "v1.0" | "beta";
  /** Return the raw Response instead of parsed JSON (for binary or text content). */
  raw?: boolean;
};

export class Graph {
  constructor(public readonly oid: string) {}

  url(path: string, version: "v1.0" | "beta" = "v1.0", query?: GraphRequest["query"]) {
    if (!path.startsWith("/") || path.startsWith("//") || /^\/[a-z]+:/i.test(path)) {
      throw new Error(`Graph path must be relative and start with "/": ${path}`);
    }
    const u = new URL(`${config.graphBase}/${version}${path}`);
    for (const [k, v] of Object.entries(query ?? {})) {
      if (v !== undefined && v !== "") u.searchParams.set(k, String(v));
    }
    return u.toString();
  }

  async fetch(req: GraphRequest): Promise<Response> {
    const url = this.url(req.path, req.version, req.query);
    const send = async (token: string) => {
      const headers: Record<string, string> = { authorization: `Bearer ${token}`, ...req.headers };
      let body: BodyInit | undefined;
      if (req.body instanceof Uint8Array || typeof req.body === "string") {
        body = req.body as BodyInit;
      } else if (req.body !== undefined) {
        body = JSON.stringify(req.body);
        headers["content-type"] ??= "application/json";
      }
      return fetch(url, { method: req.method ?? "GET", headers, body });
    };
    let res = await send(await getGraphAccessToken(this.oid));
    if (res.status === 401) res = await send(await getGraphAccessToken(this.oid, true));
    // One polite retry on throttling.
    if (res.status === 429 || res.status === 503) {
      const wait = Math.min(Number(res.headers.get("retry-after") ?? 2), 10) * 1000;
      await new Promise((r) => setTimeout(r, wait));
      res = await send(await getGraphAccessToken(this.oid));
    }
    if (!res.ok) {
      const text = await res.text();
      let code = String(res.status);
      let message = text.slice(0, 2000);
      try {
        const j = JSON.parse(text);
        code = j.error?.code ?? code;
        message = j.error?.message ?? message;
      } catch {}
      throw new GraphError(res.status, code, message, res.headers.get("request-id") ?? undefined);
    }
    return res;
  }

  async call<T = any>(req: GraphRequest): Promise<T> {
    const res = await this.fetch(req);
    if (res.status === 204 || res.status === 202) return { status: res.status, ok: true } as T;
    const ct = res.headers.get("content-type") ?? "";
    if (ct.includes("json")) return (await res.json()) as T;
    const text = await res.text();
    return (text ? { status: res.status, body: text } : { status: res.status, ok: true }) as T;
  }

  get<T = any>(path: string, query?: GraphRequest["query"], headers?: Record<string, string>) {
    return this.call<T>({ path, query, headers });
  }
  post<T = any>(path: string, body?: unknown, headers?: Record<string, string>) {
    return this.call<T>({ method: "POST", path, body: body ?? {}, headers });
  }
  patch<T = any>(path: string, body: unknown, headers?: Record<string, string>) {
    return this.call<T>({ method: "PATCH", path, body, headers });
  }
  delete(path: string) {
    return this.call({ method: "DELETE", path });
  }

  /** Download bytes from Graph (follows the pre-authenticated redirect for drive content). */
  async bytes(path: string): Promise<{ data: Buffer; contentType: string }> {
    const res = await this.fetch({ path });
    return { data: Buffer.from(await res.arrayBuffer()), contentType: res.headers.get("content-type") ?? "application/octet-stream" };
  }
}

/** "/me" or "/users/{id}" for a mailbox, calendar owner or user. */
export function principal(mailbox?: string | null): string {
  return mailbox && mailbox.trim() && mailbox.trim().toLowerCase() !== "me" ? `/users/${encodeURIComponent(mailbox.trim())}` : "/me";
}

export const enc = encodeURIComponent;
