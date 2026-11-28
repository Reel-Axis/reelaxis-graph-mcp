import { config } from "@/lib/config";
import { json, options } from "@/lib/http";

export const dynamic = "force-dynamic";
export const GET = () =>
  json(
    {
      resource: `${config.baseUrl}/mcp`,
      authorization_servers: [config.baseUrl],
      scopes_supported: ["graph"],
      bearer_methods_supported: ["header"],
      resource_name: "ReelAxis Microsoft 365",
    },
    200,
    { "cache-control": "public, max-age=300" },
  );
export const OPTIONS = options;
