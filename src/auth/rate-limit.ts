import { KV_KEYS } from "../types.js";
import { sha256Hex } from "./crypto.js";

export const MAX_FAILED_ATTEMPTS = 5;
export const RATE_LIMIT_WINDOW_SECONDS = 15 * 60; // 15 minutes

interface RateLimitRecord {
  attempts: number[];
}

export interface RateLimitStatus {
  limited: boolean;
  remaining: number;
  retryAfterSeconds: number;
}

export function getClientIp(request: Request): string {
  const cfIp = request.headers.get("CF-Connecting-IP");
  if (cfIp && cfIp.trim().length > 0) return cfIp.trim();
  const xff = request.headers.get("X-Forwarded-For");
  if (xff) {
    const first = xff.split(",")[0]?.trim();
    if (first) return first;
  }
  return "127.0.0.1";
}

async function rateLimitKey(ip: string): Promise<string> {
  const hash = await sha256Hex(ip);
  return `${KV_KEYS.rateLimitPrefix}${hash}`;
}

async function readRecord(kv: KVNamespace, key: string, nowMs: number): Promise<number[]> {
  const raw = await kv.get(key);
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw) as Partial<RateLimitRecord>;
    if (!Array.isArray(parsed.attempts)) return [];
    const cutoff = nowMs - RATE_LIMIT_WINDOW_SECONDS * 1000;
    return parsed.attempts.filter((ts): ts is number => typeof ts === "number" && ts > cutoff);
  } catch {
    return [];
  }
}

export async function checkAuthRateLimit(
  kv: KVNamespace,
  request: Request,
  nowMs = Date.now()
): Promise<RateLimitStatus> {
  const key = await rateLimitKey(getClientIp(request));
  const attempts = await readRecord(kv, key, nowMs);
  if (attempts.length >= MAX_FAILED_ATTEMPTS) {
    const oldest = attempts[0] ?? nowMs;
    const retryAfterSeconds = Math.max(
      1,
      Math.ceil((oldest + RATE_LIMIT_WINDOW_SECONDS * 1000 - nowMs) / 1000)
    );
    return {
      limited: true,
      remaining: 0,
      retryAfterSeconds,
    };
  }
  return {
    limited: false,
    remaining: MAX_FAILED_ATTEMPTS - attempts.length,
    retryAfterSeconds: 0,
  };
}

export async function recordFailedAuthAttempt(
  kv: KVNamespace,
  request: Request,
  nowMs = Date.now()
): Promise<RateLimitStatus> {
  const key = await rateLimitKey(getClientIp(request));
  const attempts = await readRecord(kv, key, nowMs);
  attempts.push(nowMs);
  const record: RateLimitRecord = { attempts };
  await kv.put(key, JSON.stringify(record), {
    expirationTtl: RATE_LIMIT_WINDOW_SECONDS,
  });
  const limited = attempts.length >= MAX_FAILED_ATTEMPTS;
  const oldest = attempts[0] ?? nowMs;
  const retryAfterSeconds = limited
    ? Math.max(1, Math.ceil((oldest + RATE_LIMIT_WINDOW_SECONDS * 1000 - nowMs) / 1000))
    : 0;
  return {
    limited,
    remaining: Math.max(0, MAX_FAILED_ATTEMPTS - attempts.length),
    retryAfterSeconds,
  };
}

export async function clearAuthRateLimit(kv: KVNamespace, request: Request): Promise<void> {
  const key = await rateLimitKey(getClientIp(request));
  await kv.delete(key);
}
