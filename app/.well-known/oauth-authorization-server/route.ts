import { authServerMetadata, json, options } from "@/lib/http";

export const dynamic = "force-dynamic";
export const GET = () => json(authServerMetadata(), 200, { "cache-control": "public, max-age=300" });
export const OPTIONS = options;
