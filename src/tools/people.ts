import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { getUser } from "../lib/entra";
import { graphScopes } from "../lib/scopes";
import { defineTool } from "./helpers";

export function registerPeopleTools(server: McpServer) {
  defineTool(
    server,
    "me",
    {
      title: "Who am I",
      description: "The signed-in user's profile, time zone, and the Microsoft Graph permissions granted to this connector (use to check the connection).",
      input: z.object({}),
      annotations: { readOnlyHint: true },
    },
    async (_a, { graph, oid }) => {
      const [me, settings, user] = await Promise.all([
        graph.get("/me", { $select: "id,displayName,mail,userPrincipalName,jobTitle,department,officeLocation" }),
        graph.get("/me/mailboxSettings", { $select: "timeZone,workingHours" }).catch(() => null),
        getUser(oid),
      ]);
      const granted = (user?.grantedScopes ?? []).map((s) => s.replace("https://graph.microsoft.com/", ""));
      const missing = graphScopes().filter((s) => !granted.some((g) => g.toLowerCase() === s.toLowerCase()));
      return { ...me, time_zone: settings?.timeZone, working_hours: settings?.workingHours, granted_scopes: granted, missing_scopes: missing };
    },
  );

  defineTool(
    server,
    "users_search",
    {
      title: "Find people in the directory",
      description: "Look up colleagues (or shared mailboxes) in the company directory by name or email.",
      input: z.object({ query: z.string(), top: z.number().int().min(1).max(50).default(10) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const q = a.query.replace(/"/g, "");
      const r = await graph.get(
        "/users",
        { $search: `"displayName:${q}" OR "mail:${q}" OR "userPrincipalName:${q}"`, $top: a.top, $select: "id,displayName,mail,userPrincipalName,jobTitle,department" },
        { ConsistencyLevel: "eventual" },
      );
      return r.value;
    },
  );

  defineTool(
    server,
    "people_relevant",
    {
      title: "People I work with",
      description: "People most relevant to you (frequent contacts, inside and outside the company), optionally filtered by name. Good for resolving a first name to an email.",
      input: z.object({ query: z.string().optional(), top: z.number().int().min(1).max(50).default(10) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get("/me/people", {
        $search: a.query ? `"${a.query.replace(/"/g, "")}"` : undefined,
        $top: a.top,
        $select: "displayName,scoredEmailAddresses,jobTitle,companyName,userPrincipalName",
      });
      return r.value;
    },
  );
}
