// Microsoft sign-in and Microsoft Graph, for a person's own Outlook.com
// mailbox and calendar (owner decision, 2026-12-16).
//
// Why Graph and not IMAP: Microsoft stopped accepting app passwords for
// Outlook.com over IMAP in 2024, and Outlook.com has no CalDAV. Graph with the
// person's own consent is the one route that covers mail and calendar.
//
// The app is a PUBLIC client (no client secret): authorization code with PKCE.
// The person signs in at Microsoft, on Microsoft's own page, and this server
// never sees their Microsoft password. It keeps one refresh token per person,
// sealed (`./seal.ts`), in `OUTLOOK_KV`, under that person's user id.
//
// No logging calls, ever: tokens pass through here.

import { DEPLOYED_HOSTNAME } from "../mcp/api-handler";
import type { Env } from "../env";
import { randomId, seal, sha256, toBase64Url, unseal } from "./seal";

const AUTHORITY = "https://login.microsoftonline.com/common/oauth2/v2.0";
export const GRAPH = "https://graph.microsoft.com/v1.0";

/** What the person is asked to allow, and nothing more. */
export const OUTLOOK_SCOPES = [
  "offline_access",
  "openid",
  "email",
  "User.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "Calendars.ReadWrite",
].join(" ");

export const OUTLOOK_CALLBACK_PATH = "/outlook/callback";
export const OUTLOOK_ROUTE_PREFIX = "/outlook/";

/** A sign-in link works for ten minutes. */
const STATE_TTL_SECONDS = 600;

const OUTLOOK_TOKEN_KEY_PREFIX = "outlook:v1:";

export function redirectUri(): string {
  return `https://${DEPLOYED_HOSTNAME}${OUTLOOK_CALLBACK_PATH}`;
}

/** Thrown when Outlook is not set up on this server, or not connected for this person. */
export class OutlookNotConnectedError extends Error {
  constructor(readonly reason: "not-configured" | "not-connected" | "reconnect") {
    super(`outlook-${reason}`);
    this.name = "OutlookNotConnectedError";
  }
}

/** Thrown when Graph answers with an error. Carries the status and Graph's code only. */
export class GraphError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
  ) {
    super(`graph-${status}-${code}`);
    this.name = "GraphError";
  }
}

interface StoredTokens {
  rt: string;
  at: string;
  atExp: number;
  email: string | null;
  connectedAt: string;
}

interface SignInState {
  userId: string;
  verifier: string;
  exp: number;
}

interface TokenResponse {
  access_token?: string;
  refresh_token?: string;
  expires_in?: number;
  error?: string;
}

function configured(env: Env): string {
  const id = env.OUTLOOK_CLIENT_ID;
  if (typeof id !== "string" || id.trim() === "") throw new OutlookNotConnectedError("not-configured");
  if (typeof env.OUTLOOK_SEAL_KEY !== "string" || env.OUTLOOK_SEAL_KEY.length < 16) {
    throw new OutlookNotConnectedError("not-configured");
  }
  return id.trim();
}

/**
 * Build the Microsoft sign-in link for one person. The state carries their
 * user id and the PKCE verifier, sealed, so the callback knows whose mailbox
 * it is connecting and nobody can forge or read the link's state.
 */
export async function signInLink(env: Env, userId: string): Promise<string> {
  const clientId = configured(env);
  const verifier = randomId(48);
  const challenge = toBase64Url(
    new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))),
  );
  const state: SignInState = {
    userId,
    verifier,
    exp: Math.floor(Date.now() / 1000) + STATE_TTL_SECONDS,
  };
  const params = new URLSearchParams({
    client_id: clientId,
    response_type: "code",
    redirect_uri: redirectUri(),
    response_mode: "query",
    scope: OUTLOOK_SCOPES,
    state: await seal(env.OUTLOOK_SEAL_KEY, "state", state),
    code_challenge: challenge,
    code_challenge_method: "S256",
    prompt: "select_account",
  });
  return `${AUTHORITY}/authorize?${params.toString()}`;
}

async function tokenRequest(env: Env, body: Record<string, string>): Promise<TokenResponse> {
  const clientId = configured(env);
  const response = await fetch(`${AUTHORITY}/token`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: clientId, scope: OUTLOOK_SCOPES, ...body }).toString(),
  });
  let parsed: TokenResponse = {};
  try {
    parsed = (await response.json()) as TokenResponse;
  } catch {
    parsed = {};
  }
  if (!response.ok) return { error: typeof parsed.error === "string" ? parsed.error : `http-${response.status}` };
  return parsed;
}

async function store(env: Env, userId: string, tokens: StoredTokens): Promise<void> {
  const sealed = await seal(env.OUTLOOK_SEAL_KEY, "token", tokens);
  await env.OUTLOOK_KV.put(`${OUTLOOK_TOKEN_KEY_PREFIX}${userId}`, sealed);
}

async function load(env: Env, userId: string): Promise<StoredTokens | null> {
  const sealed = await env.OUTLOOK_KV.get(`${OUTLOOK_TOKEN_KEY_PREFIX}${userId}`);
  if (sealed === null) return null;
  return unseal<StoredTokens>(env.OUTLOOK_SEAL_KEY, "token", sealed);
}

/** Forget a person's Outlook connection. */
export async function disconnect(env: Env, userId: string): Promise<void> {
  await env.OUTLOOK_KV.delete(`${OUTLOOK_TOKEN_KEY_PREFIX}${userId}`);
}

/** The connected Outlook address, or null when Outlook is not connected. */
export async function connectedAccount(
  env: Env,
  userId: string,
): Promise<{ email: string | null; connectedAt: string } | null> {
  configured(env);
  const tokens = await load(env, userId);
  return tokens === null ? null : { email: tokens.email, connectedAt: tokens.connectedAt };
}

/**
 * Finish a sign-in: called by the callback route with Microsoft's code and the
 * sealed state. Answers the connected address, or a short refusal word.
 */
export async function completeSignIn(
  env: Env,
  code: string,
  sealedState: string,
): Promise<{ ok: true; email: string | null } | { ok: false; reason: string }> {
  configured(env);
  const state = await unseal<SignInState>(env.OUTLOOK_SEAL_KEY, "state", sealedState);
  if (state === null || typeof state.userId !== "string" || typeof state.verifier !== "string") {
    return { ok: false, reason: "lien-invalide" };
  }
  if (state.exp < Math.floor(Date.now() / 1000)) return { ok: false, reason: "lien-expire" };
  const answer = await tokenRequest(env, {
    grant_type: "authorization_code",
    code,
    redirect_uri: redirectUri(),
    code_verifier: state.verifier,
  });
  if (!answer.access_token || !answer.refresh_token) {
    return { ok: false, reason: answer.error ?? "refus-microsoft" };
  }
  let email: string | null = null;
  const me = await fetch(`${GRAPH}/me?$select=mail,userPrincipalName`, {
    headers: { authorization: `Bearer ${answer.access_token}` },
  });
  if (me.ok) {
    const body = (await me.json()) as { mail?: string | null; userPrincipalName?: string | null };
    email = body.mail ?? body.userPrincipalName ?? null;
  }
  await store(env, state.userId, {
    rt: answer.refresh_token,
    at: answer.access_token,
    atExp: Math.floor(Date.now() / 1000) + (answer.expires_in ?? 3600) - 120,
    email,
    connectedAt: new Date().toISOString(),
  });
  return { ok: true, email };
}

/** A valid access token for this person, refreshed when needed. */
async function accessToken(env: Env, userId: string): Promise<string> {
  configured(env);
  const tokens = await load(env, userId);
  if (tokens === null) throw new OutlookNotConnectedError("not-connected");
  if (tokens.atExp > Math.floor(Date.now() / 1000)) return tokens.at;
  const answer = await tokenRequest(env, { grant_type: "refresh_token", refresh_token: tokens.rt });
  if (!answer.access_token) {
    if (answer.error === "invalid_grant" || answer.error === "interaction_required") {
      throw new OutlookNotConnectedError("reconnect");
    }
    throw new GraphError(502, answer.error ?? "token-refresh-failed");
  }
  const next: StoredTokens = {
    ...tokens,
    at: answer.access_token,
    rt: answer.refresh_token ?? tokens.rt,
    atExp: Math.floor(Date.now() / 1000) + (answer.expires_in ?? 3600) - 120,
  };
  await store(env, userId, next);
  return next.at;
}

/**
 * Call Graph for this person. Times are asked in Paris time, bodies as plain
 * text. Answers the parsed JSON, or null for an empty answer (204, 202).
 */
export async function graph<T = unknown>(
  env: Env,
  userId: string,
  path: string,
  init: { method?: string; body?: unknown; headers?: Record<string, string> } = {},
): Promise<T> {
  const token = await accessToken(env, userId);
  const headers: Record<string, string> = {
    authorization: `Bearer ${token}`,
    prefer: 'outlook.timezone="Europe/Paris", outlook.body-content-type="text"',
    ...init.headers,
  };
  let body: string | undefined;
  if (init.body !== undefined) {
    headers["content-type"] = "application/json";
    body = JSON.stringify(init.body);
  }
  const url = path.startsWith("https://") ? path : `${GRAPH}${path}`;
  if (!url.startsWith(`${GRAPH}/`)) throw new GraphError(400, "url-outside-graph");
  const response = await fetch(url, { method: init.method ?? "GET", headers, body });
  if (response.status === 401) throw new OutlookNotConnectedError("reconnect");
  if (!response.ok) {
    let code = "error";
    try {
      const err = (await response.json()) as { error?: { code?: string } };
      if (typeof err.error?.code === "string") code = err.error.code.slice(0, 80);
    } catch {
      code = "error";
    }
    throw new GraphError(response.status, code);
  }
  if (response.status === 204 || response.status === 202) return null as T;
  const text = await response.text();
  return (text === "" ? null : JSON.parse(text)) as T;
}

/** A short, stable fingerprint of a value, for the pending-action check. */
export async function fingerprint(value: unknown): Promise<string> {
  return sha256(JSON.stringify(value));
}
