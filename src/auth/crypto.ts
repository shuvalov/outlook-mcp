const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder();

const SESSION_KEY_DOMAIN = "admin-session-v1";
const VAULT_HKDF_SALT = "outlook-vault-v1";
const VAULT_HKDF_INFO = "oauth-kv-aes-gcm";

export class MisconfiguredAuthError extends Error {
  constructor() {
    super("Server misconfigured: AUTH_PASSPHRASE secret is not set.");
    this.name = "MisconfiguredAuthError";
  }
}

/**
 * Fail-closed check for AUTH_PASSPHRASE.
 * Returns the trimmed passphrase or throws MisconfiguredAuthError (mapped to HTTP 500).
 */
export function requirePassphrase(passphrase: string | undefined): string {
  if (typeof passphrase !== "string" || passphrase.trim().length === 0) {
    throw new MisconfiguredAuthError();
  }
  return passphrase;
}

export function isPassphraseConfigured(passphrase: string | undefined): boolean {
  return typeof passphrase === "string" && passphrase.trim().length > 0;
}

/**
 * Constant-time comparison of two arbitrary strings by hashing both with SHA-256
 * and comparing the 32-byte digests with crypto.subtle.timingSafeEqual.
 */
export async function timingSafeStringEqual(a: string, b: string): Promise<boolean> {
  const [digestA, digestB] = await Promise.all([
    crypto.subtle.digest("SHA-256", textEncoder.encode(a)),
    crypto.subtle.digest("SHA-256", textEncoder.encode(b)),
  ]);
  return timingSafeBufferEqual(new Uint8Array(digestA), new Uint8Array(digestB));
}

function timingSafeBufferEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false;
  const subtle = crypto.subtle as SubtleCrypto & {
    timingSafeEqual?: (x: BufferSource, y: BufferSource) => boolean;
  };
  if (typeof subtle.timingSafeEqual === "function") {
    return subtle.timingSafeEqual(a, b);
  }
  // Fallback for Node.js environments during unit tests where SubtleCrypto.timingSafeEqual
  // may not exist (Workers runtime always provides crypto.subtle.timingSafeEqual).
  let diff = 0;
  for (let i = 0; i < a.byteLength; i++) {
    diff |= (a[i] ?? 0) ^ (b[i] ?? 0);
  }
  return diff === 0;
}

export async function verifyPassphrase(
  submitted: string,
  configured: string | undefined
): Promise<boolean> {
  const expected = requirePassphrase(configured);
  return timingSafeStringEqual(submitted, expected);
}

export async function sha256Hex(value: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", textEncoder.encode(value));
  return bytesToHex(new Uint8Array(digest));
}

export async function sha256Base64Url(value: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", textEncoder.encode(value));
  return bytesToBase64Url(new Uint8Array(digest));
}

export function randomToken(byteLength = 32): string {
  const bytes = new Uint8Array(byteLength);
  crypto.getRandomValues(bytes);
  return bytesToBase64Url(bytes);
}

export function bytesToHex(bytes: Uint8Array): string {
  let out = "";
  for (const b of bytes) {
    out += b.toString(16).padStart(2, "0");
  }
  return out;
}

export function bytesToBase64Url(bytes: Uint8Array): string {
  let binary = "";
  for (const b of bytes) {
    binary += String.fromCharCode(b);
  }
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

export function base64UrlToBytes(input: string): Uint8Array {
  const normalized = input.replace(/-/g, "+").replace(/_/g, "/");
  const padLen = (4 - (normalized.length % 4)) % 4;
  const padded = normalized + "=".repeat(padLen);
  const binary = atob(padded);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

/**
 * Derive an HMAC-SHA256 signing key from AUTH_PASSPHRASE using fixed domain separation:
 * rawKey = HMAC-SHA256(key=AUTH_PASSPHRASE, msg="admin-session-v1").
 */
export async function deriveSessionHmacKey(passphrase: string): Promise<CryptoKey> {
  const baseKey = await crypto.subtle.importKey(
    "raw",
    textEncoder.encode(passphrase),
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"]
  );
  const derivedBytes = await crypto.subtle.sign(
    "HMAC",
    baseKey,
    textEncoder.encode(SESSION_KEY_DOMAIN)
  );
  return crypto.subtle.importKey(
    "raw",
    derivedBytes,
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign", "verify"]
  );
}

/**
 * Derive an AES-256-GCM key from AUTH_PASSPHRASE via HKDF-SHA256
 * to encrypt Outlook app credentials and OAuth tokens at rest in OAUTH_KV.
 */
async function deriveVaultAesKey(passphrase: string): Promise<CryptoKey> {
  const ikm = await crypto.subtle.importKey(
    "raw",
    textEncoder.encode(passphrase),
    "HKDF",
    false,
    ["deriveKey"]
  );
  return crypto.subtle.deriveKey(
    {
      name: "HKDF",
      hash: "SHA-256",
      salt: textEncoder.encode(VAULT_HKDF_SALT),
      info: textEncoder.encode(VAULT_HKDF_INFO),
    },
    ikm,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"]
  );
}

interface EncryptedEnvelope {
  v: 1;
  iv: string;
  ct: string;
}

export async function encryptJson<T>(data: T, passphrase: string | undefined): Promise<string> {
  const secret = requirePassphrase(passphrase);
  const key = await deriveVaultAesKey(secret);
  const iv = new Uint8Array(12);
  crypto.getRandomValues(iv);
  const plaintext = textEncoder.encode(JSON.stringify(data));
  const ciphertext = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, plaintext);
  const envelope: EncryptedEnvelope = {
    v: 1,
    iv: bytesToBase64Url(iv),
    ct: bytesToBase64Url(new Uint8Array(ciphertext)),
  };
  return JSON.stringify(envelope);
}

export async function decryptJson<T>(
  stored: string,
  passphrase: string | undefined
): Promise<T> {
  const secret = requirePassphrase(passphrase);
  const envelope = JSON.parse(stored) as Partial<EncryptedEnvelope>;
  if (envelope.v !== 1 || typeof envelope.iv !== "string" || typeof envelope.ct !== "string") {
    throw new Error("Invalid encrypted vault payload");
  }
  const key = await deriveVaultAesKey(secret);
  const iv = base64UrlToBytes(envelope.iv);
  const ciphertext = base64UrlToBytes(envelope.ct);
  const plaintext = await crypto.subtle.decrypt({ name: "AES-GCM", iv }, key, ciphertext);
  return JSON.parse(textDecoder.decode(plaintext)) as T;
}
