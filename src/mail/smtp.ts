// Sending one message through iCloud's SMTP submission server (owner decision,
// 2026-12-16).
//
// This is reached from exactly one place: the send commit in
// `src/mcp/tools/send.ts`, after the person said yes to the exact message the
// preview showed. Nothing in the autonomous layer can reach it.
//
// One connection, one message, then QUIT. The opportunistic TLS upgrade runs
// right after the first greeting exchange, and the sign-in is written only on
// the upgraded socket. A reply that is not the expected one stops everything
// and nothing further is written.
//
// No logging calls, ever: the sign-in line carries the password.

import type { Principal } from "../principal";
import { writeSmtpAuthPlainCommand } from "./credentials";
import { connectSmtpSubmission } from "./socket";

const ENCODER = new TextEncoder();
const DECODER = new TextDecoder();

/** The whole exchange must finish within this time. */
const SMTP_DEADLINE_MS = 25_000;

/** Why a send failed, in a closed vocabulary. Server text is never echoed. */
export type SmtpFailure =
  | "connect"
  | "tls"
  | "auth"
  | "sender-refused"
  | "recipient-refused"
  | "message-refused"
  | "timeout"
  | "protocol";

export class SmtpSendError extends Error {
  constructor(
    readonly failure: SmtpFailure,
    readonly code: number | null,
  ) {
    super(`smtp-${failure}`);
    this.name = "SmtpSendError";
  }
}

interface Reply {
  code: number;
  lines: string[];
}

class ReplyReader {
  private buffer = "";
  private readonly reader: ReadableStreamDefaultReader<Uint8Array>;

  constructor(readable: ReadableStream<Uint8Array>) {
    this.reader = readable.getReader();
  }

  async next(): Promise<Reply> {
    const lines: string[] = [];
    for (;;) {
      const newline = this.buffer.indexOf("\r\n");
      if (newline >= 0) {
        const line = this.buffer.slice(0, newline);
        this.buffer = this.buffer.slice(newline + 2);
        if (!/^\d{3}[ -]/.test(line) && !/^\d{3}$/.test(line)) {
          throw new SmtpSendError("protocol", null);
        }
        lines.push(line.slice(4));
        if (line.length === 3 || line[3] === " ") {
          return { code: Number(line.slice(0, 3)), lines };
        }
        continue;
      }
      const { value, done } = await this.reader.read();
      if (done) throw new SmtpSendError("protocol", null);
      this.buffer += DECODER.decode(value, { stream: true });
      if (this.buffer.length > 64 * 1024) throw new SmtpSendError("protocol", null);
    }
  }

  release(): void {
    try {
      this.reader.releaseLock();
    } catch {
      // Already released.
    }
  }
}

function expect(reply: Reply, wanted: number, failure: SmtpFailure): void {
  if (Math.floor(reply.code / 100) !== Math.floor(wanted / 100)) {
    throw new SmtpSendError(failure, reply.code);
  }
}

/** Reject an address that could break the command line. */
function safeAddress(address: string): string {
  if (!/^[^\s<>\r\n\0]+@[^\s<>\r\n\0]+$/.test(address)) {
    throw new SmtpSendError("recipient-refused", null);
  }
  return address;
}

/**
 * Turn the built message into the DATA body: CRLF line ends, dot-stuffed, and
 * ended with the lone dot line.
 */
export function dataBody(message: Uint8Array): Uint8Array {
  const text = DECODER.decode(message).replace(/\r?\n/g, "\r\n");
  const stuffed = text
    .split("\r\n")
    .map((line) => (line.startsWith(".") ? `.${line}` : line))
    .join("\r\n");
  const ending = stuffed.endsWith("\r\n") ? "" : "\r\n";
  return ENCODER.encode(`${stuffed}${ending}.\r\n`);
}

/**
 * Send one built message from the signed-in person's iCloud account.
 * Answers the server's final acceptance code.
 */
export async function sendViaIcloud(
  principal: Principal,
  envelopeFrom: string,
  recipients: string[],
  message: Uint8Array,
): Promise<{ code: number }> {
  if (recipients.length === 0) throw new SmtpSendError("recipient-refused", null);
  const from = safeAddress(envelopeFrom);
  const rcpts = recipients.map(safeAddress);

  let timer: ReturnType<typeof setTimeout> | undefined;
  const deadline = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new SmtpSendError("timeout", null)), SMTP_DEADLINE_MS);
  });

  let socket: Socket;
  try {
    socket = connectSmtpSubmission();
  } catch {
    throw new SmtpSendError("connect", null);
  }

  const run = async (): Promise<{ code: number }> => {
    // Plain phase: greeting, EHLO, the upgrade request.
    let reader = new ReplyReader(socket.readable);
    let writer = socket.writable.getWriter();
    expect(await reader.next(), 220, "connect");
    await writer.write(ENCODER.encode("EHLO mcp.290studios.com\r\n"));
    expect(await reader.next(), 250, "protocol");
    await writer.write(ENCODER.encode("STARTTLS\r\n"));
    expect(await reader.next(), 220, "tls");
    reader.release();
    writer.releaseLock();

    // Upgraded phase. Everything from here goes over TLS.
    let secure: Socket;
    try {
      secure = socket.startTls();
    } catch {
      throw new SmtpSendError("tls", null);
    }
    socket = secure;
    reader = new ReplyReader(secure.readable);
    writer = secure.writable.getWriter();
    await writer.write(ENCODER.encode("EHLO mcp.290studios.com\r\n"));
    expect(await reader.next(), 250, "tls");

    await writeSmtpAuthPlainCommand(writer, principal);
    expect(await reader.next(), 235, "auth");

    await writer.write(ENCODER.encode(`MAIL FROM:<${from}>\r\n`));
    expect(await reader.next(), 250, "sender-refused");
    for (const rcpt of rcpts) {
      await writer.write(ENCODER.encode(`RCPT TO:<${rcpt}>\r\n`));
      expect(await reader.next(), 250, "recipient-refused");
    }
    await writer.write(ENCODER.encode("DATA\r\n"));
    expect(await reader.next(), 354, "message-refused");
    await writer.write(dataBody(message));
    const accepted = await reader.next();
    expect(accepted, 250, "message-refused");
    try {
      await writer.write(ENCODER.encode("QUIT\r\n"));
    } catch {
      // The message is already accepted; a failed goodbye changes nothing.
    }
    return { code: accepted.code };
  };

  try {
    return await Promise.race([run(), deadline]);
  } catch (err) {
    if (err instanceof SmtpSendError) throw err;
    throw new SmtpSendError("protocol", null);
  } finally {
    if (timer !== undefined) clearTimeout(timer);
    try {
      await socket.close();
    } catch {
      // Already closed.
    }
  }
}
