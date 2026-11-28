// End-to-end: real Next.js production server + mock Entra/Graph + official MCP client.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { Client, StreamableHTTPClientTransport } from "@modelcontextprotocol/client";
import { startMock, log, state, TENANT } from "./mock-microsoft.mjs";

const MOCK = 4010, APP = 3100, BASE = `http://localhost:${APP}`;
const REDIRECT = "https://claude.ai/api/mcp/auth_callback";
let mock, app;

before(async () => {
  mock = await startMock(MOCK);
  app = spawn(process.execPath, ["node_modules/next/dist/bin/next", "start", "-p", String(APP)], {
    env: {
      ...process.env,
      PUBLIC_BASE_URL: BASE,
      ENTRA_TENANT_ID: TENANT,
      ENTRA_CLIENT_ID: "test-client",
      ENTRA_CLIENT_SECRET: "test-secret",
      ENTRA_AUTHORITY: `http://localhost:${MOCK}`,
      GRAPH_BASE: `http://localhost:${MOCK}`,
      TOKEN_ENCRYPTION_KEY: randomBytes(32).toString("base64"),
      ALLOW_MEMORY_STORE: "1",
    },
    stdio: ["ignore", "pipe", "pipe"],
  });
  app.stderr.on("data", (d) => process.env.DEBUG && process.stderr.write(d));
  for (let i = 0; i < 60; i++) {
    try { if ((await fetch(BASE)).ok) return; } catch {}
    await new Promise((r) => setTimeout(r, 500));
  }
  throw new Error("app did not start");
});
after(() => { app?.kill("SIGKILL"); mock?.closeAllConnections(); mock?.close(); });

const pkce = () => {
  const verifier = randomBytes(32).toString("base64url");
  return { verifier, challenge: createHash("sha256").update(verifier).digest("base64url") };
};

async function register(redirect = REDIRECT) {
  return fetch(`${BASE}/register`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ redirect_uris: [redirect], client_name: "Claude" }) });
}

/** Full browser-less authorize: /authorize -> mock Entra -> /callback -> client redirect. */
async function authorize(clientId, challenge) {
  const u = new URL(`${BASE}/authorize`);
  Object.entries({ response_type: "code", client_id: clientId, redirect_uri: REDIRECT, code_challenge: challenge, code_challenge_method: "S256", state: "xyz", resource: `${BASE}/mcp` }).forEach(([k, v]) => u.searchParams.set(k, v));
  let res = await fetch(u, { redirect: "manual" });
  assert.equal(res.status, 302);
  const entra = new URL(res.headers.get("location"));
  assert.equal(entra.searchParams.get("code_challenge_method"), "S256");
  assert.match(entra.searchParams.get("scope"), /Mail\.Send\.Shared/);
  assert.match(entra.searchParams.get("scope"), /OnlineMeetingTranscript\.Read\.All/);
  res = await fetch(entra, { redirect: "manual" }); // mock Entra bounces to /callback
  res = await fetch(res.headers.get("location"), { redirect: "manual" });
  assert.equal(res.status, 302);
  return new URL(res.headers.get("location"));
}

async function token(params) {
  return fetch(`${BASE}/token`, { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams(params) });
}

let tokens, clientId;

test("discovery and 401 challenge", async () => {
  const r = await fetch(`${BASE}/mcp`, { method: "POST", headers: { "content-type": "application/json" }, body: "{}" });
  assert.equal(r.status, 401);
  assert.match(r.headers.get("www-authenticate"), /resource_metadata=.*oauth-protected-resource\/mcp/);
  const prm = await (await fetch(`${BASE}/.well-known/oauth-protected-resource/mcp`)).json();
  assert.equal(prm.resource, `${BASE}/mcp`);
  const as = await (await fetch(`${BASE}/.well-known/oauth-authorization-server`)).json();
  assert.equal(as.registration_endpoint, `${BASE}/register`);
  assert.deepEqual(as.code_challenge_methods_supported, ["S256"]);
});

test("registration rejects non-allowlisted redirect URIs", async () => {
  const bad = await register("https://evil.example/cb");
  assert.equal(bad.status, 400);
  const loop = await register("http://127.0.0.1:5555/callback");
  assert.equal(loop.status, 201);
});

test("authorization code flow with PKCE", async () => {
  const reg = await register();
  assert.equal(reg.status, 201);
  clientId = (await reg.json()).client_id;
  const { verifier, challenge } = pkce();
  const back = await authorize(clientId, challenge);
  assert.equal(back.origin + back.pathname, REDIRECT);
  assert.equal(back.searchParams.get("state"), "xyz");
  assert.equal(back.searchParams.get("iss"), BASE);
  const code = back.searchParams.get("code");
  const res = await token({ grant_type: "authorization_code", code, redirect_uri: REDIRECT, client_id: clientId, code_verifier: verifier });
  assert.equal(res.status, 200);
  tokens = await res.json();
  assert.match(tokens.access_token, /^rgm_at_/);
  // Code is single-use.
  const again = await token({ grant_type: "authorization_code", code, redirect_uri: REDIRECT, client_id: clientId, code_verifier: verifier });
  assert.equal((await again.json()).error, "invalid_grant");
});

test("wrong PKCE verifier is rejected", async () => {
  const { challenge } = pkce();
  const back = await authorize(clientId, challenge);
  const res = await token({ grant_type: "authorization_code", code: back.searchParams.get("code"), redirect_uri: REDIRECT, client_id: clientId, code_verifier: pkce().verifier });
  assert.equal((await res.json()).error, "invalid_grant");
});

test("accounts from another tenant are refused", async () => {
  state.tid = "99999999-0000-0000-0000-000000000000";
  try {
    const back = await authorize(clientId, pkce().challenge);
    assert.equal(back.searchParams.get("error"), "access_denied");
    assert.match(back.searchParams.get("error_description"), /ReelAxis/);
  } finally {
    state.tid = TENANT;
  }
});

let client;
async function call(name, args = {}) {
  const r = await client.callTool({ name, arguments: args });
  return { ...r, json: (() => { try { return JSON.parse(r.content[0].text); } catch { return r.content[0].text; } })() };
}

test("MCP: connect and list tools", async () => {
  client = new Client({ name: "e2e", version: "1.0.0" });
  await client.connect(new StreamableHTTPClientTransport(new URL(`${BASE}/mcp`), { requestInit: { headers: { authorization: `Bearer ${tokens.access_token}` } } }));
  const { tools } = await client.listTools();
  const names = tools.map((t) => t.name);
  for (const n of ["contacts_search", "contact_create", "mail_send", "mail_reply", "event_create", "calendar_create", "meeting_transcript_get", "meeting_ai_insights", "chat_message_send", "file_read", "graph_request"]) {
    assert.ok(names.includes(n), `missing ${n}`);
  }
  console.log(`  ${tools.length} tools`);
});

test("MCP: me reports granted scopes", async () => {
  const r = await call("me");
  assert.equal(r.json.displayName, "Test User");
  assert.ok(r.json.granted_scopes.includes("Mail.Send.Shared"));
  assert.deepEqual(r.json.missing_scopes, []);
});

test("MCP: send as a shared mailbox", async () => {
  const r = await call("mail_send", { from_mailbox: "info@reelaxis.test", to: ["Client <client@acme.test>"], subject: "Hi", body: "<p>Hello</p>" });
  assert.equal(r.isError, undefined, r.content[0].text);
  const req = log.findLast((l) => l.path.endsWith("/sendMail"));
  assert.equal(req.path, "/v1.0/users/info@reelaxis.test/sendMail");
  assert.deepEqual(req.body.message.toRecipients, [{ emailAddress: { name: "Client", address: "client@acme.test" } }]);
  assert.equal(req.body.message.from, undefined);
});

test("MCP: send on behalf of a shared mailbox", async () => {
  await call("mail_send", { from_mailbox: "info@reelaxis.test", send_mode: "on_behalf", to: ["a@b.test"], subject: "Hi", body: "x" });
  const req = log.findLast((l) => l.path.endsWith("/sendMail"));
  assert.equal(req.path, "/v1.0/me/sendMail");
  assert.equal(req.body.message.from.emailAddress.address, "info@reelaxis.test");
});

test("MCP: large attachment goes through an upload session", async () => {
  const big = randomBytes(4 * 1024 * 1024 + 123).toString("base64");
  const r = await call("mail_send", { from_mailbox: "info@reelaxis.test", to: ["a@b.test"], subject: "Deck", body: "attached", attachments: [{ name: "deck.pdf", content_base64: big, content_type: "application/pdf" }] });
  assert.equal(r.isError, undefined, r.content[0].text);
  assert.deepEqual(r.json.attachments, ["deck.pdf"]);
  assert.equal(state.uploads.u1, 4 * 1024 * 1024 + 123);
  assert.ok(log.some((l) => l.path === "/v1.0/users/info@reelaxis.test/messages/draft-1/send"));
});

test("MCP: create calendar and Teams event in the user's time zone", async () => {
  const c = await call("calendar_create", { name: "Client launches" });
  assert.equal(c.json.id, "cal-1");
  const e = await call("event_create", { subject: "Acme kickoff", start: "2026-12-03T14:00:00", end: "2026-12-03T14:30:00", attendees: ["a@acme.test"], teams_meeting: true, calendar_id: "cal-1" });
  assert.equal(e.json.teams_join_url, "https://teams/join/1");
  const req = log.findLast((l) => l.path.endsWith("/events"));
  assert.equal(req.path, "/v1.0/me/calendars/cal-1/events");
  assert.equal(req.body.start.timeZone, "Central Standard Time");
  assert.equal(req.body.onlineMeetingProvider, "teamsForBusiness");
});

test("MCP: create a contact in a shared mailbox", async () => {
  const r = await call("contact_create", { mailbox: "info@reelaxis.test", given_name: "Pat", surname: "Doe", display_name: "Pat Doe", emails: ["pat@acme.test"], company: "Acme" });
  assert.equal(r.json.id, "ct-1");
  const req = log.findLast((l) => l.path.endsWith("/contacts"));
  assert.equal(req.path, "/v1.0/users/info@reelaxis.test/contacts");
  assert.deepEqual(req.body.emailAddresses, [{ address: "pat@acme.test", name: "Pat Doe" }]);
});

test("MCP: read a Teams transcript as speaker lines", async () => {
  const r = await call("meeting_transcript_get", { join_url: "https://teams/join/1" });
  assert.equal(r.isError, undefined, r.content[0].text);
  assert.equal(r.json.text, "Alex Kim: Morning everyone. Let's start with the Acme launch.\nSam Lee: The deck is ready for review.");
});

test("MCP: Graph errors come back as tool errors with a hint", async () => {
  const r = await call("mail_search", { mailbox: "shared@reelaxis.test" });
  assert.equal(r.isError, true);
  assert.match(r.content[0].text, /403 ErrorAccessDenied/);
  assert.match(r.content[0].text, /Full Access/);
});

test("MCP: graph_request passthrough strips OData noise and blocks foreign hosts", async () => {
  const r = await call("graph_request", { path: "/me/todo/lists" });
  assert.deepEqual(r.json, { value: [{ id: "l1", displayName: "Tasks" }] });
  const bad = await call("graph_request", { path: "https://evil.example/v1.0/me" });
  assert.equal(bad.isError, true);
});

test("refresh tokens rotate and cannot be reused", async () => {
  const r1 = await token({ grant_type: "refresh_token", refresh_token: tokens.refresh_token, client_id: clientId });
  assert.equal(r1.status, 200);
  const t2 = await r1.json();
  assert.notEqual(t2.access_token, tokens.access_token);
  const reuse = await token({ grant_type: "refresh_token", refresh_token: tokens.refresh_token, client_id: clientId });
  assert.equal((await reuse.json()).error, "invalid_grant");
  await client.close();
});
