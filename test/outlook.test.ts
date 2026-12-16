// Outlook and the send-with-approval path (owner decision, 2026-12-16).
//
// What these pin:
//   - a sealed value opens only with the same secret and the same purpose;
//   - a held action can be taken once, only by the person who held it;
//   - the SMTP body is CRLF, dot-stuffed and terminated;
//   - Paris midnight carries the right offset in winter and in summer.

import { env } from "cloudflare:test";
import { describe, expect, it } from "vitest";
import { dataBody } from "../src/mail/smtp";
import { parisMidnight } from "../src/mcp/tools/outlook";
import { holdAction, takeAction, type SendAction } from "../src/outlook/pending";
import { SealKeyMissingError, seal, unseal } from "../src/outlook/seal";

const SECRET = "a-test-secret-of-enough-length";

describe("seal", () => {
  it("round-trips a value for the same purpose", async () => {
    const sealed = await seal(SECRET, "token", { rt: "x", n: 1 });
    expect(await unseal(SECRET, "token", sealed)).toEqual({ rt: "x", n: 1 });
  });

  it("refuses another purpose, another secret, and garbage", async () => {
    const sealed = await seal(SECRET, "token", { rt: "x" });
    expect(await unseal(SECRET, "state", sealed)).toBeNull();
    expect(await unseal("another-secret-of-enough-length", "token", sealed)).toBeNull();
    expect(await unseal(SECRET, "token", "not-a-sealed-value")).toBeNull();
  });

  it("refuses to work without a real secret", async () => {
    await expect(seal(undefined, "token", {})).rejects.toBeInstanceOf(SealKeyMissingError);
    await expect(seal("short", "token", {})).rejects.toBeInstanceOf(SealKeyMissingError);
  });
});

describe("pending actions", () => {
  const action: SendAction = {
    kind: "send",
    account: "outlook",
    from: "me@example.invalid",
    to: ["you@example.invalid"],
    cc: [],
    subject: "Hello",
    text: "Body",
    replyToId: null,
    inReplyTo: null,
  };

  it("acts once, for the person who held it", async () => {
    const { confirmation } = await holdAction(env, { userId: "user-a" }, action);
    expect(await takeAction(env, { userId: "user-b" }, confirmation)).toBeNull();
    expect(await takeAction(env, { userId: "user-a" }, confirmation)).toEqual(action);
    expect(await takeAction(env, { userId: "user-a" }, confirmation)).toBeNull();
  });

  it("refuses a malformed confirmation", async () => {
    expect(await takeAction(env, { userId: "user-a" }, "x")).toBeNull();
    expect(await takeAction(env, { userId: "user-a" }, "a:b/c".repeat(5))).toBeNull();
  });
});

describe("dataBody", () => {
  it("uses CRLF, stuffs leading dots and terminates", () => {
    const out = new TextDecoder().decode(dataBody(new TextEncoder().encode("a\n.b\r\n..c")));
    expect(out).toBe("a\r\n..b\r\n...c\r\n.\r\n");
  });
});

describe("parisMidnight", () => {
  it("uses +01:00 in winter and +02:00 in summer", () => {
    expect(parisMidnight("2026-12-16")).toBe("2026-12-16T00:00:00+01:00");
    expect(parisMidnight("2027-07-01")).toBe("2027-07-01T00:00:00+02:00");
  });
});
