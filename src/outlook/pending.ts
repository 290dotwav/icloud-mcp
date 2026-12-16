// Actions that wait for the person's explicit yes: sending a mail (iCloud or
// Outlook) and changing or deleting an Outlook event (owner decision,
// 2026-12-16).
//
// A preview tool stores the exact action, sealed, under the signed-in person's
// user id and a random id, for five minutes, and answers the random id as the
// confirmation. The commit tool takes that id, reads the action back under the
// CALLER's own user id, deletes it, and only then acts. So:
//   - the commit can only do exactly what the preview showed: the action is
//     read from the store, never from the commit's arguments;
//   - one confirmation acts once;
//   - a confirmation older than five minutes does nothing;
//   - one person can never spend another person's confirmation, because the
//     key is built from the caller's own user id.

import type { Env } from "../env";
import { randomId, seal, unseal } from "./seal";

export const PENDING_TTL_SECONDS = 300;

const PENDING_KEY_PREFIX = "pending:v1:";

export interface SendAction {
  kind: "send";
  account: "icloud" | "outlook";
  from: string;
  to: string[];
  cc: string[];
  subject: string;
  text: string;
  /** Outlook only: the message this answers, so the reply is threaded. */
  replyToId: string | null;
  /** iCloud only: the Message-ID this answers, so the reply is threaded. */
  inReplyTo: string | null;
}

export interface EventChangeAction {
  kind: "event-update" | "event-delete";
  eventId: string;
  changes: Record<string, unknown> | null;
  summary: string;
}

export type PendingAction = SendAction | EventChangeAction;

interface StoredPending {
  action: PendingAction;
  exp: number;
}

/** Store an action and answer its confirmation id. */
export async function holdAction(
  env: Env,
  principal: { userId: string },
  action: PendingAction,
): Promise<{ confirmation: string; expiresAt: string }> {
  const id = randomId();
  const exp = Math.floor(Date.now() / 1000) + PENDING_TTL_SECONDS;
  const sealed = await seal(env.OUTLOOK_SEAL_KEY, "pending", { action, exp } satisfies StoredPending);
  await env.OUTLOOK_KV.put(`${PENDING_KEY_PREFIX}${principal.userId}:${id}`, sealed, {
    expirationTtl: PENDING_TTL_SECONDS,
  });
  return { confirmation: id, expiresAt: new Date(exp * 1000).toISOString() };
}

/**
 * Take an action back for the caller, once. Answers null when the
 * confirmation is unknown, already used, expired, or someone else's.
 */
export async function takeAction(
  env: Env,
  principal: { userId: string },
  confirmation: string,
): Promise<PendingAction | null> {
  if (!/^[A-Za-z0-9_-]{16,64}$/.test(confirmation)) return null;
  const key = `${PENDING_KEY_PREFIX}${principal.userId}:${confirmation}`;
  const sealed = await env.OUTLOOK_KV.get(key);
  if (sealed === null) return null;
  await env.OUTLOOK_KV.delete(key);
  const stored = await unseal<StoredPending>(env.OUTLOOK_SEAL_KEY, "pending", sealed);
  if (stored === null || stored.exp < Math.floor(Date.now() / 1000)) return null;
  return stored.action;
}
