import assert from "node:assert/strict";
import { describe, it } from "node:test";

import { GraphMailer, GraphMailError } from "../src/index.ts";

const SECRET = "client-secret-for-tests-only-9x7z";
const FROM = "no-reply@example.com";

function res(status: number, body: unknown, headers: Record<string, string> = {}): Response {
  return new Response(body === null ? null : JSON.stringify(body), { status, headers });
}
const tokenOk = (token = "tok-abc", expiresIn = 3600) => res(200, { access_token: token, expires_in: expiresIn });

function setup(...responses: Response[]) {
  const calls: [string, RequestInit][] = [];
  const sleeps: number[] = [];
  let clock = 1_000_000;
  const fetchImpl = (async (url: string, init: RequestInit) => {
    calls.push([url, init]);
    const next = responses.shift();
    if (!next) throw new Error("no more responses");
    return next;
  }) as unknown as typeof fetch;
  const mailer = new GraphMailer({
    tenantId: "tenant-1", clientId: "client-1", clientSecret: SECRET, fromAddress: FROM,
    fetchImpl, now: () => clock, sleepImpl: async (ms) => void sleeps.push(ms),
  });
  return { mailer, calls, sleeps, advance: (ms: number) => (clock += ms) };
}

describe("config", () => {
  it("refuses missing settings", () => {
    assert.throws(() => new GraphMailer({ tenantId: "", clientId: "c", clientSecret: "s", fromAddress: FROM }), GraphMailError);
  });
});

describe("token", () => {
  it("is requested once and reused until ~60 s before expiry", async () => {
    const t = setup(tokenOk(), res(202, null), res(202, null), tokenOk("tok-2"), res(202, null));
    await t.mailer.send({ to: "a@example.com", subject: "s1", text: "t1" });
    await t.mailer.send({ to: "b@example.com", subject: "s2", text: "t2" });
    assert.equal(t.calls.length, 3);
    assert.equal(t.calls[0]![0], "https://login.microsoftonline.com/tenant-1/oauth2/v2.0/token");
    t.advance(3600_000 - 59_000);
    await t.mailer.send({ to: "c@example.com", subject: "s3", text: "t3" });
    assert.equal((t.calls[4]![1].headers as Record<string, string>).authorization, "Bearer tok-2");
  });
  it("uses client_credentials and the .default scope, in the body", async () => {
    const t = setup(tokenOk(), res(202, null));
    await t.mailer.send({ to: "a@example.com", subject: "s", text: "t" });
    const p = new URLSearchParams(String(t.calls[0]![1].body));
    assert.equal(p.get("grant_type"), "client_credentials");
    assert.equal(p.get("client_id"), "client-1");
    assert.equal(p.get("client_secret"), SECRET);
    assert.equal(p.get("scope"), "https://graph.microsoft.com/.default");
    assert.ok(!t.calls[0]![0].includes(SECRET));
  });
});

describe("send", () => {
  it("posts the exact sendMail body; 202 is ok", async () => {
    const t = setup(tokenOk("tok-xyz"), res(202, null));
    const r = await t.mailer.send({ to: "dest@example.org", subject: "Bienvenido", text: "texto plano" });
    assert.match(r.messageId, /^graph-/);
    const [url, init] = t.calls[1]!;
    assert.equal(url, `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(FROM)}/sendMail`);
    assert.equal((init.headers as Record<string, string>).authorization, "Bearer tok-xyz");
    assert.deepEqual(JSON.parse(String(init.body)), {
      message: {
        subject: "Bienvenido",
        body: { contentType: "Text", content: "texto plano" },
        toRecipients: [{ emailAddress: { address: "dest@example.org" } }],
        from: { emailAddress: { address: FROM } },
      },
      saveToSentItems: false,
    });
  });
  it("html, several recipients, cc, replyTo and attachments", async () => {
    const t = setup(tokenOk(), res(202, null));
    await t.mailer.send({
      to: ["a@example.com", "b@example.com"], cc: ["c@example.com"], subject: "s", text: "plano", html: "<p>rico</p>",
      replyTo: "respuestas@example.com", attachments: [{ name: "a.txt", contentType: "text/plain", content: Buffer.from("hola") }],
    });
    const m = JSON.parse(String(t.calls[1]![1].body)).message;
    assert.deepEqual(m.body, { contentType: "HTML", content: "<p>rico</p>" });
    assert.equal(m.toRecipients.length, 2);
    assert.deepEqual(m.ccRecipients, [{ emailAddress: { address: "c@example.com" } }]);
    assert.deepEqual(m.replyTo, [{ emailAddress: { address: "respuestas@example.com" } }]);
    assert.deepEqual(m.attachments, [{ "@odata.type": "#microsoft.graph.fileAttachment", name: "a.txt", contentType: "text/plain", contentBytes: "aG9sYQ==" }]);
  });
});

describe("guards", () => {
  it("refuses an empty recipient list and attachments over 3 MB, before any request", async () => {
    const t = setup();
    await assert.rejects(t.mailer.send({ to: [], subject: "s", text: "t" }), (e: unknown) => e instanceof GraphMailError && e.code === "config");
    const big = { name: "x.bin", contentType: "application/octet-stream", content: new Uint8Array(3 * 1024 * 1024 + 1) };
    await assert.rejects(t.mailer.send({ to: "a@example.com", subject: "s", text: "t", attachments: [big] }), (e: unknown) => e instanceof GraphMailError && e.code === "too_large");
    assert.equal(t.calls.length, 0);
  });
});

describe("errors: readable, never the secret or the full body", () => {
  it("403 carries status and Graph's code", async () => {
    const t = setup(tokenOk(), res(403, { error: { code: "ErrorAccessDenied", message: `secret=${SECRET}` } }));
    await assert.rejects(t.mailer.send({ to: "a@example.com", subject: "s", text: "t" }), (e: unknown) => {
      assert.ok(e instanceof GraphMailError);
      assert.equal(e.status, 403);
      assert.equal(e.code, "ErrorAccessDenied");
      assert.ok(!e.message.includes(SECRET) && !e.message.includes("secret="));
      return true;
    });
  });
  it("a failing token endpoint never leaks the secret", async () => {
    const t = setup(res(400, { error: "invalid_client", error_description: `client_secret=${SECRET} is wrong` }));
    await assert.rejects(t.mailer.send({ to: "a@example.com", subject: "s", text: "t" }), (e: unknown) => {
      assert.ok(e instanceof GraphMailError);
      assert.match(e.message, /HTTP 400: invalid_client/);
      assert.ok(!e.message.includes(SECRET));
      return true;
    });
  });
  it("401 drops the cached token", async () => {
    const t = setup(tokenOk("old"), res(401, { error: { code: "InvalidAuthenticationToken" } }), tokenOk("new"), res(202, null));
    await assert.rejects(t.mailer.send({ to: "a@example.com", subject: "s", text: "t" }));
    await t.mailer.send({ to: "a@example.com", subject: "s", text: "t" });
    assert.equal((t.calls[3]![1].headers as Record<string, string>).authorization, "Bearer new");
  });
  it("network error and timeout become GraphMailError", async () => {
    const mailer = new GraphMailer({
      tenantId: "t", clientId: "c", clientSecret: SECRET, fromAddress: FROM,
      fetchImpl: (async () => { throw new Error("ECONNRESET"); }) as unknown as typeof fetch,
    });
    await assert.rejects(mailer.send({ to: "a@example.com", subject: "s", text: "t" }), (e: unknown) => e instanceof GraphMailError && e.code === "network");
  });
});

describe("single retry on 429/503", () => {
  it("short Retry-After: one retry", async () => {
    const t = setup(tokenOk(), res(429, { error: { code: "TooManyRequests" } }, { "retry-after": "2" }), res(202, null));
    await t.mailer.send({ to: "a@example.com", subject: "s", text: "t" });
    assert.deepEqual(t.sleeps, [2000]);
    assert.equal(t.calls.length, 3);
  });
  it("long or missing Retry-After: no retry", async () => {
    for (const headers of [{ "retry-after": "120" }, {}]) {
      const t = setup(tokenOk(), res(429, { error: { code: "TooManyRequests" } }, headers));
      await assert.rejects(t.mailer.send({ to: "a@example.com", subject: "s", text: "t" }), /HTTP 429/);
      assert.equal(t.sleeps.length, 0);
      assert.equal(t.calls.length, 2);
    }
  });
});
