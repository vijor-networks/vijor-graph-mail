/**
 * Send mail through Microsoft Graph `sendMail` with app-only client credentials (OAuth 2.0), for Microsoft 365
 * tenants that block SMTP AUTH. Zero dependencies (global fetch).
 *
 * - Token: POST https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token (grant_type=client_credentials,
 *   scope=https://graph.microsoft.com/.default), cached until ~60 s before `expires_in`.
 * - Send: POST https://graph.microsoft.com/v1.0/users/{from}/sendMail; 202 is success (no body).
 * - One retry on 429/503 when Retry-After is short (<= 5 s); a long Retry-After is left to the caller.
 * - Errors carry the HTTP status and Graph's short `error.code` only: never the response body, never the secret.
 *
 * The app needs the APPLICATION permission `Mail.Send` with admin consent; restrict it to the sending mailbox with an
 * Exchange Application Access Policy (otherwise the app may send as anyone in the tenant).
 */
import { randomUUID } from "node:crypto";

export interface MailAttachment {
  name: string;
  contentType: string;
  /** File bytes. Graph's inline limit for sendMail is about 3 MB per message. */
  content: Uint8Array;
}

export interface MailMessage {
  to: string | string[];
  subject: string;
  text: string;
  html?: string | undefined;
  cc?: string[] | undefined;
  replyTo?: string | undefined;
  attachments?: MailAttachment[] | undefined;
}

export interface GraphMailerOptions {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  /** Mailbox that sends; also the `/users/{fromAddress}/sendMail` segment. */
  fromAddress: string;
  /** Keep a copy in Sent Items (default false). */
  saveToSentItems?: boolean;
  fetchImpl?: typeof fetch;
  now?: () => number;
  timeoutMs?: number;
  sleepImpl?: (ms: number) => Promise<void>;
}

const GRAPH_SCOPE = "https://graph.microsoft.com/.default";
const DEFAULT_TIMEOUT_MS = 15_000;
const TOKEN_SAFETY_MARGIN_MS = 60_000;
const MAX_RETRY_AFTER_SECONDS = 5;
/** sendMail with inline attachments is limited to about 3 MB per message (larger files need an upload session). */
export const MAX_INLINE_ATTACHMENT_BYTES = 3 * 1024 * 1024;

export class GraphMailError extends Error {
  readonly status: number | null;
  readonly code: string | null;
  constructor(message: string, status: number | null, code: string | null, options?: { cause?: unknown }) {
    super(message, options);
    this.name = "GraphMailError";
    this.status = status;
    this.code = code;
  }
}

const recipients = (list: string | string[] | undefined) =>
  (Array.isArray(list) ? list : list ? [list] : []).map((address) => ({ emailAddress: { address } }));

function retryAfterSeconds(res: Response): number | null {
  const raw = res.headers.get("retry-after");
  if (!raw) return null;
  const n = Number(raw);
  return Number.isFinite(n) && n >= 0 ? n : null;
}

export class GraphMailer {
  private readonly opts: GraphMailerOptions;
  private readonly fetchImpl: typeof fetch;
  private readonly now: () => number;
  private readonly timeoutMs: number;
  private readonly sleepImpl: (ms: number) => Promise<void>;
  private token: { value: string; expiresAtMs: number } | null = null;

  constructor(opts: GraphMailerOptions) {
    for (const k of ["tenantId", "clientId", "clientSecret", "fromAddress"] as const) {
      if (!opts[k]) throw new GraphMailError(`GraphMailer: missing ${k}.`, null, "config");
    }
    this.opts = opts;
    this.fetchImpl = opts.fetchImpl ?? globalThis.fetch;
    this.now = opts.now ?? Date.now;
    this.timeoutMs = opts.timeoutMs ?? DEFAULT_TIMEOUT_MS;
    this.sleepImpl = opts.sleepImpl ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
  }

  /** Sends one message. Resolves with a local id (Graph returns none); rejects with GraphMailError. */
  async send(message: MailMessage): Promise<{ messageId: string }> {
    if (recipients(message.to).length === 0) throw new GraphMailError("GraphMailer: no recipients.", null, "config");
    const bytes = (message.attachments ?? []).reduce((n, a) => n + a.content.byteLength, 0);
    if (bytes > MAX_INLINE_ATTACHMENT_BYTES) throw new GraphMailError("GraphMailer: attachments over 3 MB need an upload session.", null, "too_large");
    const token = await this.getAccessToken();
    const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(this.opts.fromAddress)}/sendMail`;
    const body = JSON.stringify({
      message: {
        subject: message.subject,
        body: { contentType: message.html !== undefined ? "HTML" : "Text", content: message.html ?? message.text },
        toRecipients: recipients(message.to),
        ...(message.cc?.length ? { ccRecipients: recipients(message.cc) } : {}),
        from: { emailAddress: { address: this.opts.fromAddress } },
        ...(message.replyTo !== undefined ? { replyTo: recipients(message.replyTo) } : {}),
        ...(message.attachments?.length
          ? {
              attachments: message.attachments.map((a) => ({
                "@odata.type": "#microsoft.graph.fileAttachment",
                name: a.name,
                contentType: a.contentType,
                contentBytes: Buffer.from(a.content).toString("base64"),
              })),
            }
          : {}),
      },
      saveToSentItems: this.opts.saveToSentItems ?? false,
    });
    const res = await this.request(url, { method: "POST", headers: { authorization: `Bearer ${token}`, "content-type": "application/json" }, body });
    if (res.status === 202) return { messageId: `graph-${randomUUID()}` };
    if (res.status === 401) this.token = null;
    throw await this.errorFrom(res, "Graph sendMail failed");
  }

  private async getAccessToken(): Promise<string> {
    const nowMs = this.now();
    if (this.token && this.token.expiresAtMs > nowMs) return this.token.value;
    const url = `https://login.microsoftonline.com/${encodeURIComponent(this.opts.tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      grant_type: "client_credentials",
      client_id: this.opts.clientId,
      client_secret: this.opts.clientSecret,
      scope: GRAPH_SCOPE,
    }).toString();
    const res = await this.request(url, { method: "POST", headers: { "content-type": "application/x-www-form-urlencoded" }, body });
    if (res.status !== 200) throw await this.errorFrom(res, "Graph token request failed");
    const json = (await res.json().catch(() => null)) as { access_token?: string; expires_in?: number } | null;
    if (!json?.access_token || typeof json.expires_in !== "number") {
      throw new GraphMailError("Graph token response had no access_token/expires_in.", 200, "token_invalid");
    }
    this.token = { value: json.access_token, expiresAtMs: nowMs + Math.max(0, json.expires_in * 1000 - TOKEN_SAFETY_MARGIN_MS) };
    return json.access_token;
  }

  private async request(url: string, init: RequestInit): Promise<Response> {
    let res = await this.requestOnce(url, init);
    if (res.status === 429 || res.status === 503) {
      const wait = retryAfterSeconds(res);
      if (wait !== null && wait <= MAX_RETRY_AFTER_SECONDS) {
        await this.sleepImpl(wait * 1000);
        res = await this.requestOnce(url, init);
      }
    }
    return res;
  }

  private async requestOnce(url: string, init: RequestInit): Promise<Response> {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), this.timeoutMs);
    try {
      return await this.fetchImpl(url, { ...init, signal: controller.signal });
    } catch (err) {
      const timeout = err instanceof Error && err.name === "AbortError";
      throw new GraphMailError(timeout ? `Graph timed out after ${this.timeoutMs} ms.` : "Graph unreachable.", null, timeout ? "timeout" : "network", { cause: err });
    } finally {
      clearTimeout(timer);
    }
  }

  /** Status plus Graph's short error code, if the body has one. Never the full body, never the secret. */
  private async errorFrom(res: Response, prefix: string): Promise<GraphMailError> {
    let code: string | null = null;
    try {
      const json = (await res.json()) as { error?: { code?: unknown } | unknown } | null;
      const e = json?.error;
      if (e && typeof e === "object" && typeof (e as { code?: unknown }).code === "string") code = (e as { code: string }).code;
      else if (typeof e === "string" && /^[a-z_]{1,64}$/i.test(e)) code = e;
    } catch {
      // not JSON: ignore, never read it as raw text
    }
    return new GraphMailError(`${prefix} (HTTP ${res.status}${code ? `: ${code}` : ""}).`, res.status, code);
  }
}
