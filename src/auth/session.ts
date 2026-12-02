import type { AdminSessionPayload } from "../types.js";
import {
  base64UrlToBytes,
  bytesToBase64Url,
  deriveSessionHmacKey,
  requirePassphrase,
} from "./crypto.js";

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder();

export const SESSION_COOKIE_NAME = "outlook_mcp_session";
export const CSRF_COOKIE_NAME = "outlook_mcp_csrf";
export const SESSION_TTL_SECONDS = 7 * 24 * 60 * 60; // 7 days

export function isHttpsRequest(request: Request): boolean {
  const url = new URL(request.url);
  if (url.protocol === "https:") return true;
  const forwardedProto = request.headers.get("X-Forwarded-Proto");
  return forwardedProto === "https";
}

export function parseCookies(request: Request): Record<string, string> {
  const header = request.headers.get("Cookie");
  if (!header) return {};
  const cookies: Record<string, string> = {};
  for (const part of header.split(";")) {
    const idx = part.indexOf("=");
    if (idx === -1) continue;
    const name = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    if (name) {
      try {
        cookies[name] = decodeURIComponent(val);
      } catch {
        cookies[name] = val;
      }
    }
  }
  return cookies;
}

export function buildCookieHeader(
  name: string,
  value: string,
  options: {
    request: Request;
    maxAgeSeconds?: number;
    path?: string;
    httpOnly?: boolean;
    sameSite?: "Lax" | "Strict" | "None";
  }
): string {
  const parts = [`${name}=${encodeURIComponent(value)}`];
  parts.push(`Path=${options.path ?? "/"}`);
  if (options.httpOnly !== false) parts.push("HttpOnly");
  if (isHttpsRequest(options.request)) parts.push("Secure");
  parts.push(`SameSite=${options.sameSite ?? "Lax"}`);
  if (typeof options.maxAgeSeconds === "number") {
    parts.push(`Max-Age=${Math.max(0, Math.floor(options.maxAgeSeconds))}`);
  }
  return parts.join("; ");
}

export function buildClearCookieHeader(
  name: string,
  request: Request,
  path = "/"
): string {
  return buildCookieHeader(name, "", {
    request,
    maxAgeSeconds: 0,
    path,
  });
}

export async function createSessionToken(
  passphrase: string | undefined,
  nowSeconds = Math.floor(Date.now() / 1000)
): Promise<string> {
  const secret = requirePassphrase(passphrase);
  const payload: AdminSessionPayload = {
    sub: "owner",
    iat: nowSeconds,
    exp: nowSeconds + SESSION_TTL_SECONDS,
  };
  const payloadB64 = bytesToBase64Url(textEncoder.encode(JSON.stringify(payload)));
  const key = await deriveSessionHmacKey(secret);
  const signature = await crypto.subtle.sign("HMAC", key, textEncoder.encode(payloadB64));
  const sigB64 = bytesToBase64Url(new Uint8Array(signature));
  return `${payloadB64}.${sigB64}`;
}

export async function verifySessionToken(
  token: string | undefined,
  passphrase: string | undefined,
  nowSeconds = Math.floor(Date.now() / 1000)
): Promise<AdminSessionPayload | null> {
  if (!token) return null;
  const secret = requirePassphrase(passphrase);
  const dot = token.indexOf(".");
  if (dot <= 0 || dot === token.length - 1) return null;
  const payloadB64 = token.slice(0, dot);
  const sigB64 = token.slice(dot + 1);

  try {
    const key = await deriveSessionHmacKey(secret);
    const sigBytes = base64UrlToBytes(sigB64);
    const valid = await crypto.subtle.verify(
      "HMAC",
      key,
      sigBytes,
      textEncoder.encode(payloadB64)
    );
    if (!valid) return null;
    const payload = JSON.parse(
      textDecoder.decode(base64UrlToBytes(payloadB64))
    ) as Partial<AdminSessionPayload>;
    if (
      payload.sub !== "owner" ||
      typeof payload.iat !== "number" ||
      typeof payload.exp !== "number"
    ) {
      return null;
    }
    if (payload.exp <= nowSeconds) return null;
    return payload as AdminSessionPayload;
  } catch {
    return null;
  }
}

export async function getAuthenticatedSession(
  request: Request,
  passphrase: string | undefined
): Promise<AdminSessionPayload | null> {
  const cookies = parseCookies(request);
  return verifySessionToken(cookies[SESSION_COOKIE_NAME], passphrase);
}
