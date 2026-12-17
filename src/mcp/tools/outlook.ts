// The Outlook.com tools: the person's own Microsoft mailbox and calendar,
// through Microsoft Graph (owner decision, 2026-12-16).
//
// Boundaries, the same as the iCloud side:
//   - reading a message never marks it read (Graph's message read does not
//     change the read state, and no tool here sets it);
//   - nothing is deleted for good, and no mail goes to Deleted Items or Junk;
//   - a move only applies to a message that is already read;
//   - events are written in Paris time and never carry an attendee;
//   - changing or deleting an event, and sending a mail, wait for the person's
//     explicit yes: a preview, then a commit with the confirmation.
//
// Every stranger-written field (subjects, senders, bodies, event text) comes
// back inside the untrusted fence.

import { env } from "cloudflare:workers";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Principal } from "../../principal";
import {
  connectedAccount,
  disconnect,
  graph,
  GraphError,
  OutlookNotConnectedError,
  signInLink,
} from "../../outlook/microsoft";
import { holdAction, takeAction, type EventChangeAction } from "../../outlook/pending";
import { SealKeyMissingError } from "../../outlook/seal";
import { untrustedToolResult, type ToolResult } from "../untrusted";

const PARIS = "Europe/Paris";

/** Folders a move may never target: their content can be emptied for good. */
const NO_MOVE_TARGETS = new Set(["deleteditems", "junkemail", "recoverableitemsdeletions"]);

function ok(value: unknown): ToolResult {
  return { content: [{ type: "text", text: JSON.stringify(value) }] };
}

/** Why one message could not be moved, from a fixed vocabulary (error type and Graph status only). */
function moveFailureReason(err: unknown): string {
  if (err instanceof GraphError) {
    if (err.status === 404) {
      return "Introuvable : ce mail a sans doute déjà été déplacé ou supprimé (Outlook change l'identifiant d'un mail quand il le déplace). Cherchez-le à nouveau avec outlook_find.";
    }
    if (err.status === 429) return "Microsoft limite le nombre de demandes : réessayer dans une minute.";
    return `Microsoft a refusé la demande (statut ${err.status}).`;
  }
  return "Erreur inattendue.";
}

/** Turn any failure into a short, fixed answer. Never echoes server text. */
export function outlookError(err: unknown): ToolResult {
  let answer: Record<string, unknown>;
  if (err instanceof OutlookNotConnectedError) {
    answer =
      err.reason === "not-configured"
        ? { category: "outlook_not_configured", message: "Outlook n'est pas encore configuré sur ce serveur." }
        : err.reason === "not-connected"
          ? {
              category: "outlook_not_connected",
              message: "Outlook n'est pas connecté. Appelle outlook_connect et donne le lien à l'utilisateur.",
            }
          : {
              category: "outlook_reconnect",
              message: "Microsoft demande de reconnecter Outlook. Appelle outlook_connect et donne le lien à l'utilisateur.",
            };
  } else if (err instanceof SealKeyMissingError) {
    answer = { category: "outlook_not_configured", message: "Outlook n'est pas encore configuré sur ce serveur." };
  } else if (err instanceof GraphError) {
    answer =
      err.status === 404
        ? { category: "not_found", message: "Élément introuvable dans Outlook (déplacé ou supprimé ?)." }
        : err.status === 429
          ? { category: "rate_limited", message: "Microsoft limite les appels. Réessaie dans une minute." }
          : { category: "outlook_error", status: err.status, code: err.code, message: "Microsoft a refusé la demande." };
  } else if (err instanceof RefusalError) {
    answer = { category: "refused", message: err.message };
  } else {
    answer = { category: "outlook_error", message: "Erreur inattendue côté Outlook." };
  }
  return { isError: true, content: [{ type: "text", text: JSON.stringify(answer) }] };
}

/** A refusal this module decided, with a message written here (never server text). */
export class RefusalError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "RefusalError";
  }
}

interface GraphAddress {
  emailAddress?: { name?: string | null; address?: string | null } | null;
}

function addr(value: GraphAddress | null | undefined): string | null {
  const a = value?.emailAddress;
  if (!a) return null;
  return a.name && a.address ? `${a.name} <${a.address}>` : (a.address ?? a.name ?? null);
}

function addrs(values: GraphAddress[] | null | undefined): string[] {
  return (values ?? []).map(addr).filter((x): x is string => x !== null);
}

interface GraphMessage {
  id: string;
  subject?: string | null;
  from?: GraphAddress | null;
  toRecipients?: GraphAddress[];
  ccRecipients?: GraphAddress[];
  receivedDateTime?: string;
  isRead?: boolean;
  isDraft?: boolean;
  hasAttachments?: boolean;
  bodyPreview?: string;
  body?: { content?: string };
  parentFolderId?: string;
  internetMessageId?: string;
  conversationId?: string;
  flag?: { flagStatus?: string };
}

function messageRow(m: GraphMessage) {
  return {
    id: m.id,
    receivedAt: m.receivedDateTime ?? null,
    from: addr(m.from),
    subject: m.subject ?? "",
    isRead: m.isRead ?? null,
    flagged: m.flag?.flagStatus === "flagged",
    hasAttachments: m.hasAttachments ?? false,
    preview: (m.bodyPreview ?? "").slice(0, 200),
  };
}

const LIST_SELECT =
  "id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview,flag,parentFolderId";

/** A folder id or one of Graph's well-known names. */
const folderSchema = z
  .string()
  .min(1)
  .max(400)
  .describe(
    "Folder id from outlook_list_folders, or a well-known name: inbox, drafts, sentitems, archive.",
  );

function folderPath(folder: string): string {
  return `/me/mailFolders/${encodeURIComponent(folder)}`;
}

interface GraphFolder {
  id: string;
  displayName: string;
  parentFolderId?: string;
  childFolderCount?: number;
  unreadItemCount?: number;
  totalItemCount?: number;
}

interface GraphEvent {
  id: string;
  subject?: string | null;
  start?: { dateTime?: string; timeZone?: string };
  end?: { dateTime?: string; timeZone?: string };
  isAllDay?: boolean;
  location?: { displayName?: string | null };
  bodyPreview?: string;
  organizer?: GraphAddress;
  attendees?: GraphAddress[];
  isCancelled?: boolean;
  seriesMasterId?: string | null;
  type?: string;
  webLink?: string;
}

function eventRow(e: GraphEvent) {
  return {
    id: e.id,
    subject: e.subject ?? "",
    start: e.start?.dateTime ?? null,
    end: e.end?.dateTime ?? null,
    timeZone: e.start?.timeZone ?? PARIS,
    allDay: e.isAllDay ?? false,
    location: e.location?.displayName ?? null,
    preview: (e.bodyPreview ?? "").slice(0, 200),
    recurring: e.type === "occurrence" || e.type === "seriesMaster",
    attendeeCount: (e.attendees ?? []).length,
    cancelled: e.isCancelled ?? false,
  };
}

/** "2026-12-20T18:00" in Paris time. Seconds optional. */
const localDateTime = z
  .string()
  .regex(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2})?$/, "Format attendu : AAAA-MM-JJTHH:MM (heure de Paris)");
const localDate = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "Format attendu : AAAA-MM-JJ");

function nextDay(date: string): string {
  const d = new Date(`${date}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}

/** Midnight of a Paris calendar day, as an ISO time with Paris's offset that day. */
export function parisMidnight(date: string): string {
  const noonUtc = new Date(`${date}T12:00:00Z`);
  const name = new Intl.DateTimeFormat("en-US", { timeZone: PARIS, timeZoneName: "longOffset" })
    .formatToParts(noonUtc)
    .find((p) => p.type === "timeZoneName")?.value;
  const match = /GMT([+-]\d{2}):?(\d{2})?/.exec(name ?? "");
  const offset = match ? `${match[1]}:${match[2] ?? "00"}` : "+01:00";
  return `${date}T00:00:00${offset}`;
}

/** Build Graph's start/end for a timed or an all-day event, in Paris time. */
function timing(input: { start?: string; end?: string; date?: string; endDate?: string }) {
  if (input.date !== undefined) {
    const endDate = input.endDate !== undefined ? nextDay(input.endDate) : nextDay(input.date);
    return {
      isAllDay: true,
      start: { dateTime: `${input.date}T00:00:00`, timeZone: PARIS },
      end: { dateTime: `${endDate}T00:00:00`, timeZone: PARIS },
    };
  }
  if (input.start === undefined || input.end === undefined) {
    throw new RefusalError("Donne soit date (journée entière), soit start et end (heure de Paris).");
  }
  if (input.end <= input.start) throw new RefusalError("La fin doit être après le début.");
  return {
    isAllDay: false,
    start: { dateTime: input.start.length === 16 ? `${input.start}:00` : input.start, timeZone: PARIS },
    end: { dateTime: input.end.length === 16 ? `${input.end}:00` : input.end, timeZone: PARIS },
  };
}

export function registerOutlookTools(server: McpServer, principal: Promise<Principal>): void {
  // ------------------------------------------------------------ connection
  server.registerTool(
    "outlook_connect",
    {
      description:
        "Get the link that connects the user's Outlook.com mailbox and calendar to this server. " +
        "Give the link to the user: they open it, sign in at Microsoft and allow access. " +
        "The link works for 10 minutes. Also tells whether Outlook is already connected.",
    },
    async () => {
      try {
        const actor = await principal;
        const current = await connectedAccount(env, actor.userId);
        const link = await signInLink(env, actor.userId);
        return ok({
          connected: current !== null,
          account: current?.email ?? null,
          link,
          linkValidFor: "10 minutes",
          note: "L'utilisateur ouvre le lien, se connecte chez Microsoft et accepte. Rien d'autre à faire.",
        });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_status",
    {
      description: "Tell whether Outlook is connected, and which address.",
    },
    async () => {
      try {
        const actor = await principal;
        const current = await connectedAccount(env, actor.userId);
        return ok({ connected: current !== null, account: current?.email ?? null, since: current?.connectedAt ?? null });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_disconnect",
    {
      description:
        "Forget the user's Outlook connection on this server. Only when the user asks for it.",
    },
    async () => {
      try {
        const actor = await principal;
        await disconnect(env, actor.userId);
        return ok({ disconnected: true });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  // ------------------------------------------------------------ mail reads
  server.registerTool(
    "outlook_list_folders",
    {
      description:
        "List the Outlook mail folders (top level, or the subfolders of one folder), with unread and total counts.",
      inputSchema: z.object({
        parent: folderSchema.optional().describe("List the subfolders of this folder instead of the top level."),
      }),
    },
    async ({ parent }) => {
      try {
        const actor = await principal;
        const path =
          parent === undefined
            ? "/me/mailFolders?$top=100"
            : `${folderPath(parent)}/childFolders?$top=100`;
        const res = await graph<{ value: GraphFolder[] }>(env, actor.userId, path);
        const folders = res.value.map((f) => ({
          id: f.id,
          name: f.displayName,
          subfolders: f.childFolderCount ?? 0,
          unread: f.unreadItemCount ?? 0,
          total: f.totalItemCount ?? 0,
        }));
        return untrustedToolResult({ count: folders.length }, { folders });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_list_messages",
    {
      description:
        "List messages in one Outlook folder, newest first. Does not mark anything read. " +
        "Use unreadOnly or readOnly to filter.",
      inputSchema: z.object({
        folder: folderSchema.default("inbox"),
        limit: z.number().int().min(1).max(50).default(25),
        skip: z.number().int().min(0).max(5000).default(0),
        unreadOnly: z.boolean().default(false),
        readOnly: z.boolean().default(false),
      }),
    },
    async ({ folder, limit, skip, unreadOnly, readOnly }) => {
      try {
        const actor = await principal;
        const params = new URLSearchParams({
          $top: String(limit),
          $skip: String(skip),
          $select: LIST_SELECT,
          $orderby: "receivedDateTime desc",
        });
        if (unreadOnly) params.set("$filter", "isRead eq false");
        else if (readOnly) params.set("$filter", "isRead eq true");
        const res = await graph<{ value: GraphMessage[]; "@odata.nextLink"?: string }>(
          env,
          actor.userId,
          `${folderPath(folder)}/messages?${params.toString()}`,
        );
        const messages = res.value.map(messageRow);
        return untrustedToolResult(
          { folder, count: messages.length, skip, more: res["@odata.nextLink"] !== undefined },
          { messages },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_find",
    {
      description:
        "Search the whole Outlook mailbox (subject, sender, body). Does not mark anything read. " +
        "Results are by relevance, not by date.",
      inputSchema: z.object({
        query: z.string().min(1).max(200),
        limit: z.number().int().min(1).max(50).default(25),
      }),
    },
    async ({ query, limit }) => {
      try {
        const actor = await principal;
        const cleaned = query.replace(/["\\]/g, " ").trim();
        const params = new URLSearchParams({
          $search: `"${cleaned}"`,
          $top: String(limit),
          $select: LIST_SELECT,
        });
        const res = await graph<{ value: GraphMessage[] }>(
          env,
          actor.userId,
          `/me/messages?${params.toString()}`,
        );
        const messages = res.value.map(messageRow);
        return untrustedToolResult({ count: messages.length }, { messages });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_get_message",
    {
      description:
        "Read one Outlook message in full (plain text body, recipients, attachment names). " +
        "It stays unread if it was unread.",
      inputSchema: z.object({
        id: z.string().min(1).max(400),
        maxChars: z.number().int().min(500).max(100_000).default(20_000),
      }),
    },
    async ({ id, maxChars }) => {
      try {
        const actor = await principal;
        const m = await graph<GraphMessage>(
          env,
          actor.userId,
          `/me/messages/${encodeURIComponent(id)}?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,isDraft,hasAttachments,body,internetMessageId,conversationId,flag,parentFolderId`,
        );
        let attachments: { name: string; size: number; type: string }[] = [];
        if (m.hasAttachments) {
          const a = await graph<{ value: { name?: string; size?: number; contentType?: string }[] }>(
            env,
            actor.userId,
            `/me/messages/${encodeURIComponent(id)}/attachments?$select=name,size,contentType`,
          );
          attachments = a.value.map((x) => ({ name: x.name ?? "", size: x.size ?? 0, type: x.contentType ?? "" }));
        }
        const body = m.body?.content ?? "";
        return untrustedToolResult(
          { id: m.id, isRead: m.isRead ?? null, truncated: body.length > maxChars },
          {
            from: addr(m.from),
            to: addrs(m.toRecipients),
            cc: addrs(m.ccRecipients),
            receivedAt: m.receivedDateTime ?? null,
            subject: m.subject ?? "",
            body: body.slice(0, maxChars),
            attachments,
            internetMessageId: m.internetMessageId ?? null,
          },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  // ------------------------------------------------------------ mail writes
  server.registerTool(
    "outlook_move",
    {
      description:
        "Move Outlook messages to another folder (filing). Only messages that are already read are moved; " +
        "unread ones are left where they are and reported. Never to Deleted Items or Junk. Up to 25 at once.",
      inputSchema: z.object({
        ids: z.array(z.string().min(1).max(400)).min(1).max(25),
        destination: folderSchema,
      }),
    },
    async ({ ids, destination }) => {
      try {
        const actor = await principal;
        if (NO_MOVE_TARGETS.has(destination.toLowerCase())) {
          throw new RefusalError("Déplacer vers Éléments supprimés ou Courrier indésirable est interdit.");
        }
        // Graph v1.0 has no wellKnownName property on a folder: selecting it is refused with a 400
        // (seen 2026-12-17). The forbidden folders are recognised by their id instead.
        const target = await graph<GraphFolder>(env, actor.userId, `${folderPath(destination)}?$select=id,displayName`);
        for (const name of NO_MOVE_TARGETS) {
          let forbidden: GraphFolder | null = null;
          try {
            forbidden = await graph<GraphFolder>(env, actor.userId, `${folderPath(name)}?$select=id`);
          } catch (err) {
            if (err instanceof OutlookNotConnectedError) throw err;
            // A mailbox without this folder (a personal account has no recoverable-items folder) has nothing to guard.
            if (name === "recoverableitemsdeletions") continue;
            throw err;
          }
          if (forbidden && forbidden.id === target.id) {
            throw new RefusalError("Déplacer vers Éléments supprimés ou Courrier indésirable est interdit.");
          }
        }
        const moved: string[] = [];
        const leftUnread: string[] = [];
        const failed: string[] = [];
        const failures: { id: string; reason: string }[] = [];
        const newIds: { id: string; newId: string }[] = [];
        for (const id of ids) {
          try {
            const m = await graph<GraphMessage>(env, actor.userId, `/me/messages/${encodeURIComponent(id)}?$select=id,isRead`);
            if (m.isRead !== true) {
              leftUnread.push(id);
              continue;
            }
            const after = await graph<GraphMessage | null>(env, actor.userId, `/me/messages/${encodeURIComponent(id)}/move`, {
              method: "POST",
              body: { destinationId: target.id },
            });
            moved.push(id);
            // Outlook gives a moved message a new id; the old one no longer works.
            if (after && typeof after.id === "string" && after.id !== id) newIds.push({ id, newId: after.id });
          } catch (err) {
            if (err instanceof OutlookNotConnectedError) throw err;
            failed.push(id);
            failures.push({ id, reason: moveFailureReason(err) });
          }
        }
        return untrustedToolResult(
          { moved: moved.length, leftUnread: leftUnread.length, failed: failed.length },
          { destination: target.displayName, leftUnreadIds: leftUnread, failedIds: failed, failures, newIds },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_trash",
    {
      description:
        "Move ONE Outlook message to Deleted Items, where it can be moved back. Only for the mail of a " +
        "sign-in code you have just used (owner decision, 2026-12-16). Read or unread.",
      inputSchema: z.object({ id: z.string().min(1).max(400) }),
    },
    async ({ id }) => {
      try {
        const actor = await principal;
        await graph(env, actor.userId, `/me/messages/${encodeURIComponent(id)}/move`, {
          method: "POST",
          body: { destinationId: "deleteditems" },
        });
        return untrustedToolResult({ moved: true, destination: "deleteditems" }, {});
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_create_draft",
    {
      description:
        "Write a draft in the Outlook Drafts folder (nothing is sent). For a reply, give replyToId: " +
        "the draft is threaded and quotes the original. To actually send, use mail_send_preview.",
      inputSchema: z.object({
        to: z.array(z.string().email()).max(20).default([]),
        cc: z.array(z.string().email()).max(20).default([]),
        subject: z.string().max(500).default(""),
        text: z.string().max(100_000),
        replyToId: z.string().min(1).max(400).optional(),
      }),
    },
    async ({ to, cc, subject, text, replyToId }) => {
      try {
        const actor = await principal;
        const recipients = (list: string[]) => list.map((address) => ({ emailAddress: { address } }));
        let draft: GraphMessage;
        if (replyToId !== undefined) {
          draft = await graph<GraphMessage>(env, actor.userId, `/me/messages/${encodeURIComponent(replyToId)}/createReply`, {
            method: "POST",
            body: { comment: text },
          });
          const patch: Record<string, unknown> = {};
          if (to.length > 0) patch.toRecipients = recipients(to);
          if (cc.length > 0) patch.ccRecipients = recipients(cc);
          if (subject !== "") patch.subject = subject;
          if (Object.keys(patch).length > 0) {
            draft = await graph<GraphMessage>(env, actor.userId, `/me/messages/${encodeURIComponent(draft.id)}`, {
              method: "PATCH",
              body: patch,
            });
          }
        } else {
          draft = await graph<GraphMessage>(env, actor.userId, "/me/messages", {
            method: "POST",
            body: {
              subject,
              body: { contentType: "Text", content: text },
              toRecipients: recipients(to),
              ccRecipients: recipients(cc),
            },
          });
        }
        return untrustedToolResult(
          { draftId: draft.id, sent: false, folder: "drafts" },
          { to: addrs(draft.toRecipients), cc: addrs(draft.ccRecipients), subject: draft.subject ?? subject },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  // ------------------------------------------------------------ calendar
  server.registerTool(
    "outlook_list_calendars",
    {
      description: "List the Outlook calendars.",
    },
    async () => {
      try {
        const actor = await principal;
        const res = await graph<{ value: { id: string; name: string; isDefaultCalendar?: boolean; canEdit?: boolean }[] }>(
          env,
          actor.userId,
          "/me/calendars?$select=id,name,isDefaultCalendar,canEdit",
        );
        return untrustedToolResult(
          { count: res.value.length, timeZone: PARIS },
          { calendars: res.value.map((c) => ({ id: c.id, name: c.name, default: c.isDefaultCalendar ?? false, canEdit: c.canEdit ?? false })) },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_list_events",
    {
      description:
        "List Outlook events between two dates (Paris time), repeating events expanded. " +
        "All calendars unless calendarId is given. At most 62 days per call.",
      inputSchema: z.object({
        from: localDate,
        to: localDate.describe("Last day included."),
        calendarId: z.string().min(1).max(400).optional(),
        query: z.string().max(100).optional().describe("Keep only events whose subject contains this text."),
      }),
    },
    async ({ from, to, calendarId, query }) => {
      try {
        const actor = await principal;
        const span = (Date.parse(`${to}T00:00:00Z`) - Date.parse(`${from}T00:00:00Z`)) / 86_400_000;
        if (!(span >= 0) || span > 62) throw new RefusalError("Période invalide : au plus 62 jours, fin après début.");
        const params = new URLSearchParams({
          startDateTime: parisMidnight(from),
          endDateTime: parisMidnight(nextDay(to)),
          $top: "200",
          $orderby: "start/dateTime",
          $select: "id,subject,start,end,isAllDay,location,bodyPreview,attendees,isCancelled,type,seriesMasterId",
        });
        const base = calendarId === undefined ? "/me/calendarView" : `/me/calendars/${encodeURIComponent(calendarId)}/calendarView`;
        const res = await graph<{ value: GraphEvent[] }>(env, actor.userId, `${base}?${params.toString()}`);
        let events = res.value.map(eventRow);
        if (query !== undefined && query.trim() !== "") {
          const q = query.toLowerCase();
          events = events.filter((e) => e.subject.toLowerCase().includes(q));
        }
        return untrustedToolResult({ count: events.length, timeZone: PARIS }, { events });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_create_event",
    {
      description:
        "Add an event to an Outlook calendar, in Paris time, with no attendee (nobody is invited, ever). " +
        "Give start and end (AAAA-MM-JJTHH:MM) or date (and endDate) for a whole day. " +
        "Refused if an event with the same subject already exists that day, unless allowDuplicate is true.",
      inputSchema: z.object({
        subject: z.string().min(1).max(255),
        start: localDateTime.optional(),
        end: localDateTime.optional(),
        date: localDate.optional(),
        endDate: localDate.optional(),
        location: z.string().max(255).optional(),
        notes: z.string().max(10_000).optional(),
        calendarId: z.string().min(1).max(400).optional(),
        allowDuplicate: z.boolean().default(false),
      }),
    },
    async (input) => {
      try {
        const actor = await principal;
        const when = timing(input);
        const day = when.start.dateTime.slice(0, 10);
        if (!input.allowDuplicate) {
          const params = new URLSearchParams({
            startDateTime: parisMidnight(day),
            endDateTime: parisMidnight(nextDay(day)),
            $top: "100",
            $select: "id,subject",
          });
          const same = await graph<{ value: GraphEvent[] }>(env, actor.userId, `/me/calendarView?${params.toString()}`);
          const wanted = input.subject.trim().toLowerCase();
          const dup = same.value.find((e) => (e.subject ?? "").trim().toLowerCase() === wanted);
          if (dup !== undefined) {
            return untrustedToolResult(
              { created: false, reason: "duplicate", existingId: dup.id },
              { subject: dup.subject ?? "" },
            );
          }
        }
        const path =
          input.calendarId === undefined ? "/me/events" : `/me/calendars/${encodeURIComponent(input.calendarId)}/events`;
        const created = await graph<GraphEvent>(env, actor.userId, path, {
          method: "POST",
          body: {
            subject: input.subject,
            ...when,
            location: input.location !== undefined ? { displayName: input.location } : undefined,
            body: input.notes !== undefined ? { contentType: "Text", content: input.notes } : undefined,
            attendees: [],
            isReminderOn: false,
          },
        });
        return untrustedToolResult({ created: true, id: created.id, timeZone: PARIS }, { event: eventRow(created) });
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_update_event",
    {
      description:
        "Prepare a change to one Outlook event (subject, time, place, notes). Nothing changes yet: " +
        "show the returned preview to the user and call outlook_commit with the confirmation ONLY after " +
        "the user explicitly says yes. The confirmation works once, for 5 minutes. " +
        "Refused for an event that has attendees.",
      inputSchema: z.object({
        id: z.string().min(1).max(400),
        subject: z.string().min(1).max(255).optional(),
        start: localDateTime.optional(),
        end: localDateTime.optional(),
        date: localDate.optional(),
        endDate: localDate.optional(),
        location: z.string().max(255).optional(),
        notes: z.string().max(10_000).optional(),
      }),
    },
    async (input) => {
      try {
        const actor = await principal;
        const current = await graph<GraphEvent>(
          env,
          actor.userId,
          `/me/events/${encodeURIComponent(input.id)}?$select=id,subject,start,end,isAllDay,location,bodyPreview,attendees,type`,
        );
        if ((current.attendees ?? []).length > 0) {
          throw new RefusalError("Cet événement a des invités : le modifier les préviendrait. Refusé.");
        }
        const changes: Record<string, unknown> = {};
        if (input.subject !== undefined) changes.subject = input.subject;
        if (input.date !== undefined || input.start !== undefined || input.end !== undefined) {
          Object.assign(changes, timing(input));
        }
        if (input.location !== undefined) changes.location = { displayName: input.location };
        if (input.notes !== undefined) changes.body = { contentType: "Text", content: input.notes };
        if (Object.keys(changes).length === 0) throw new RefusalError("Aucun changement demandé.");
        const summary = `Modifier « ${current.subject ?? ""} » (${current.start?.dateTime ?? "?"})`;
        const action: EventChangeAction = { kind: "event-update", eventId: current.id, changes, summary };
        const held = await holdAction(env, actor, action);
        return untrustedToolResult(
          {
            confirmation: held.confirmation,
            expiresAt: held.expiresAt,
            instruction: "Montre cet aperçu à l'utilisateur. Appelle outlook_commit seulement après son oui explicite.",
          },
          { before: eventRow(current), changes },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_delete_event",
    {
      description:
        "Prepare deleting one Outlook event. Nothing is deleted yet: show the preview to the user and call " +
        "outlook_commit with the confirmation ONLY after the user explicitly says yes. " +
        "Refused for an event that has attendees.",
      inputSchema: z.object({ id: z.string().min(1).max(400) }),
    },
    async ({ id }) => {
      try {
        const actor = await principal;
        const current = await graph<GraphEvent>(
          env,
          actor.userId,
          `/me/events/${encodeURIComponent(id)}?$select=id,subject,start,end,isAllDay,location,attendees,type`,
        );
        if ((current.attendees ?? []).length > 0) {
          throw new RefusalError("Cet événement a des invités : le supprimer les préviendrait. Refusé.");
        }
        const summary = `Supprimer « ${current.subject ?? ""} » (${current.start?.dateTime ?? "?"})`;
        const held = await holdAction(env, actor, { kind: "event-delete", eventId: current.id, changes: null, summary });
        return untrustedToolResult(
          {
            confirmation: held.confirmation,
            expiresAt: held.expiresAt,
            instruction: "Montre cet aperçu à l'utilisateur. Appelle outlook_commit seulement après son oui explicite.",
          },
          { event: eventRow(current) },
        );
      } catch (err) {
        return outlookError(err);
      }
    },
  );

  server.registerTool(
    "outlook_commit",
    {
      description:
        "Apply an Outlook event change or deletion that the user explicitly approved, with the confirmation " +
        "from outlook_update_event or outlook_delete_event. Never call it without the user's yes.",
      inputSchema: z.object({ confirmation: z.string().min(16).max(64) }),
    },
    async ({ confirmation }) => {
      try {
        const actor = await principal;
        const action = await takeAction(env, actor, confirmation);
        if (action === null || (action.kind !== "event-update" && action.kind !== "event-delete")) {
          throw new RefusalError("Confirmation inconnue, déjà utilisée ou expirée (5 min). Refais l'aperçu.");
        }
        if (action.kind === "event-delete") {
          await graph(env, actor.userId, `/me/events/${encodeURIComponent(action.eventId)}`, { method: "DELETE" });
          return ok({ done: true, action: action.summary });
        }
        const updated = await graph<GraphEvent>(env, actor.userId, `/me/events/${encodeURIComponent(action.eventId)}`, {
          method: "PATCH",
          body: action.changes,
        });
        return untrustedToolResult({ done: true }, { event: eventRow(updated) });
      } catch (err) {
        return outlookError(err);
      }
    },
  );
}
