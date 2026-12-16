// Sealing for the Outlook tokens, the Microsoft sign-in link's state and the
// pending actions that wait for the person's yes (owner decision, 2026-12-16).
//
// AES-GCM with a key derived from the `OUTLOOK_SEAL_KEY` Worker secret and a
// purpose label, so a value sealed for one purpose never opens as another.
// A sealed value is base64url text: a fresh 12-byte nonce, then the ciphertext.
//
// No logging calls, ever: what passes through here is a credential.

const encoder = new TextEncoder();
const decoder = new TextDecoder();

/** Thrown when sealing is impossible because the secret is not set. */
export class SealKeyMissingError extends Error {
  constructor() {
    super("outlook-seal-key-missing");
    this.name = "SealKeyMissingError";
  }
}

export type SealPurpose = "token" | "state" | "pending";

async function keyFor(secret: string | undefined, purpose: SealPurpose): Promise<CryptoKey> {
  if (typeof secret !== "string" || secret.length < 16) throw new SealKeyMissingError();
  const base = await crypto.subtle.importKey("raw", encoder.encode(secret), "HKDF", false, [
    "deriveKey",
  ]);
  return crypto.subtle.deriveKey(
    {
      name: "HKDF",
      hash: "SHA-256",
      salt: encoder.encode("outlook-seal-v1"),
      info: encoder.encode(purpose),
    },
    base,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"],
  );
}

export function toBase64Url(bytes: Uint8Array): string {
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

export function fromBase64Url(text: string): Uint8Array | null {
  if (!/^[A-Za-z0-9_-]*$/.test(text)) return null;
  const padded = text.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((text.length + 3) % 4);
  try {
    const binary = atob(padded);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i);
    return out;
  } catch {
    return null;
  }
}

/** Seal a JSON value for one purpose. */
export async function seal(
  secret: string | undefined,
  purpose: SealPurpose,
  value: unknown,
): Promise<string> {
  const key = await keyFor(secret, purpose);
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const plain = encoder.encode(JSON.stringify(value));
  const cipher = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, plain));
  const out = new Uint8Array(iv.length + cipher.length);
  out.set(iv, 0);
  out.set(cipher, iv.length);
  return toBase64Url(out);
}

/** Open a sealed value, or answer null when it is not one of ours. */
export async function unseal<T>(
  secret: string | undefined,
  purpose: SealPurpose,
  sealed: string,
): Promise<T | null> {
  const key = await keyFor(secret, purpose);
  const bytes = fromBase64Url(sealed);
  if (bytes === null || bytes.length < 13) return null;
  try {
    const plain = await crypto.subtle.decrypt(
      { name: "AES-GCM", iv: bytes.slice(0, 12) },
      key,
      bytes.slice(12),
    );
    return JSON.parse(decoder.decode(plain)) as T;
  } catch {
    return null;
  }
}

/** A random, unguessable id in base64url. */
export function randomId(bytes = 18): string {
  return toBase64Url(crypto.getRandomValues(new Uint8Array(bytes)));
}

/** SHA-256 of a string, base64url. */
export async function sha256(text: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", encoder.encode(text));
  return toBase64Url(new Uint8Array(digest));
}
