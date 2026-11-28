// Minimal stand-in for Entra ID and Microsoft Graph, for end-to-end tests.
import http from "node:http";

export const TENANT = "11111111-2222-3333-4444-555555555555";
export const log = [];
export const state = { tid: TENANT, uploads: {} };

const b64 = (o) => Buffer.from(JSON.stringify(o)).toString("base64url");
const idToken = () => `${b64({ alg: "none" })}.${b64({ tid: state.tid, oid: "user-oid-1", preferred_username: "chris@reelaxis.test", name: "Test User" })}.sig`;

const VTT = `WEBVTT

00:00:01.000 --> 00:00:04.000
<v Alex Kim>Morning everyone.</v>

00:00:04.500 --> 00:00:06.000
<v Alex Kim>Let's start with the Acme launch.</v>

00:00:06.500 --> 00:00:09.000
<v Sam Lee>The deck is ready for review.</v>
`;

function send(res, status, body, headers = {}) {
  const isStr = typeof body === "string";
  res.writeHead(status, { "content-type": isStr ? "text/plain" : "application/json", ...headers });
  res.end(isStr ? body : JSON.stringify(body));
}

export function startMock(port) {
  const server = http.createServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const raw = Buffer.concat(chunks);
    const url = new URL(req.url, `http://localhost:${port}`);
    const p = decodeURIComponent(url.pathname);
    let body = null;
    try { body = JSON.parse(raw.toString()); } catch {}
    log.push({ method: req.method, path: p, query: Object.fromEntries(url.searchParams), body, auth: req.headers.authorization, size: raw.length, headers: req.headers });

    // ---- Entra ----
    if (p === `/${TENANT}/oauth2/v2.0/authorize`) {
      const back = new URL(url.searchParams.get("redirect_uri"));
      back.searchParams.set("code", "entra-code-1");
      back.searchParams.set("state", url.searchParams.get("state"));
      return send(res, 302, "", { location: back.toString() });
    }
    if (p === `/${TENANT}/oauth2/v2.0/token`) {
      const f = new URLSearchParams(raw.toString());
      if (f.get("client_secret") !== "test-secret") return send(res, 401, { error: "invalid_client" });
      if (f.get("grant_type") === "authorization_code") {
        if (!f.get("code_verifier")) return send(res, 400, { error: "invalid_request" });
        return send(res, 200, { access_token: "graph-at-1", refresh_token: "graph-rt-1", id_token: idToken(), expires_in: 3600, scope: f.get("scope") });
      }
      if (f.get("grant_type") === "refresh_token") {
        if (f.get("refresh_token") === "revoked") return send(res, 400, { error: "invalid_grant" });
        return send(res, 200, { access_token: "graph-at-2", refresh_token: "graph-rt-2", expires_in: 3600, scope: f.get("scope") });
      }
    }

    // ---- Upload session target ----
    if (p.startsWith("/upload/")) {
      const id = p.split("/")[2];
      state.uploads[id] = (state.uploads[id] ?? 0) + raw.length;
      return send(res, req.method === "PUT" ? 200 : 405, {});
    }

    // ---- Graph ----
    if (!p.startsWith("/v1.0/")) return send(res, 404, { error: { code: "NotFound", message: p } });
    if (!req.headers.authorization?.startsWith("Bearer graph-at-")) return send(res, 401, { error: { code: "InvalidAuthenticationToken", message: "bad token" } });
    const g = p.slice(5);
    const M = req.method;

    if (M === "GET" && g === "/me") return send(res, 200, { id: "user-oid-1", displayName: "Test User", mail: "chris@reelaxis.test" });
    if (M === "GET" && g === "/me/mailboxSettings/timeZone") return send(res, 200, { value: "Central Standard Time" });
    if (M === "GET" && g === "/me/mailboxSettings") return send(res, 200, { timeZone: "Central Standard Time" });
    if (M === "POST" && /^\/(me|users\/[^/]+)\/sendMail$/.test(g)) return send(res, 202, "");
    if (M === "POST" && /^\/(me|users\/[^/]+)\/messages$/.test(g)) return send(res, 201, { id: "draft-1", webLink: "https://outlook/draft-1" });
    if (M === "POST" && g.endsWith("/attachments/createUploadSession")) return send(res, 201, { uploadUrl: `http://localhost:${port}/upload/u1` });
    if (M === "POST" && g.endsWith("/attachments")) return send(res, 201, { id: "att-1" });
    if (M === "POST" && g.endsWith("/send")) return send(res, 202, "");
    if (M === "GET" && g === "/users/shared@reelaxis.test/messages") return send(res, 403, { error: { code: "ErrorAccessDenied", message: "Access is denied." } });
    if (M === "POST" && g === "/me/calendars") return send(res, 201, { id: "cal-1", name: body?.name });
    if (M === "POST" && /\/events$/.test(g)) return send(res, 201, { id: "evt-1", subject: body.subject, start: body.start, end: body.end, webLink: "https://outlook/evt-1", onlineMeeting: body.isOnlineMeeting ? { joinUrl: "https://teams/join/1" } : null });
    if (M === "GET" && g === "/me/onlineMeetings") return send(res, 200, { value: [{ id: "mtg-1", subject: "Acme sync" }] });
    if (M === "GET" && g === "/me/onlineMeetings/mtg-1/transcripts") return send(res, 200, { value: [{ id: "tr-1", createdDateTime: "2026-11-20T15:00:00Z" }] });
    if (M === "GET" && g === "/me/onlineMeetings/mtg-1/transcripts/tr-1/content") return send(res, 200, VTT, { "content-type": "text/vtt" });
    if (M === "POST" && /^\/(me|users\/[^/]+)\/contacts$/.test(g)) return send(res, 201, { id: "ct-1", ...body });
    if (M === "GET" && g === "/me/todo/lists") return send(res, 200, { "@odata.context": "x", value: [{ id: "l1", displayName: "Tasks" }] });
    return send(res, 404, { error: { code: "NotFound", message: `mock has no route for ${M} ${g}` } });
  });
  return new Promise((r) => server.listen(port, () => r(server)));
}
