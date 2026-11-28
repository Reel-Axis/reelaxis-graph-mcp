import { Redis } from "@upstash/redis";

/** Minimal key-value store. Values are strings; callers encrypt anything sensitive. */
export interface Store {
  get(key: string): Promise<string | null>;
  set(key: string, value: string, ttlSeconds?: number): Promise<void>;
  del(key: string): Promise<void>;
  /** Atomically read and delete (single-use codes and tokens). */
  take(key: string): Promise<string | null>;
}

class UpstashStore implements Store {
  constructor(private redis: Redis) {}
  async get(key: string) {
    const v = await this.redis.get<string>(key);
    return v == null ? null : typeof v === "string" ? v : JSON.stringify(v);
  }
  async set(key: string, value: string, ttl?: number) {
    if (ttl) await this.redis.set(key, value, { ex: ttl });
    else await this.redis.set(key, value);
  }
  async del(key: string) {
    await this.redis.del(key);
  }
  async take(key: string) {
    const v = await this.redis.getdel<string>(key);
    return v == null ? null : typeof v === "string" ? v : JSON.stringify(v);
  }
}

class MemoryStore implements Store {
  private m = new Map<string, { v: string; exp?: number }>();
  private live(key: string) {
    const e = this.m.get(key);
    if (!e) return null;
    if (e.exp && e.exp < Date.now()) {
      this.m.delete(key);
      return null;
    }
    return e.v;
  }
  async get(key: string) {
    return this.live(key);
  }
  async set(key: string, v: string, ttl?: number) {
    this.m.set(key, { v, exp: ttl ? Date.now() + ttl * 1000 : undefined });
  }
  async del(key: string) {
    this.m.delete(key);
  }
  async take(key: string) {
    const v = this.live(key);
    this.m.delete(key);
    return v;
  }
}

let store: Store | undefined;

export function getStore(): Store {
  if (store) return store;
  const url = process.env.UPSTASH_REDIS_REST_URL || process.env.KV_REST_API_URL;
  const token = process.env.UPSTASH_REDIS_REST_TOKEN || process.env.KV_REST_API_TOKEN;
  if (url && token) {
    store = new UpstashStore(new Redis({ url, token, automaticDeserialization: false }));
  } else if (process.env.NODE_ENV !== "production" || process.env.ALLOW_MEMORY_STORE === "1") {
    // Local development and tests only. Tokens vanish on restart.
    const g = globalThis as unknown as { __graphMcpMemStore?: Store };
    store = g.__graphMcpMemStore ??= new MemoryStore();
  } else {
    throw new Error("Upstash Redis is not configured (UPSTASH_REDIS_REST_URL / UPSTASH_REDIS_REST_TOKEN)");
  }
  return store;
}
