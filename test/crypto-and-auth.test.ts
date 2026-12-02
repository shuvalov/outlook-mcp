import { describe, expect, it } from "vitest";
import {
  MisconfiguredAuthError,
  decryptJson,
  encryptJson,
  requirePassphrase,
  verifyPassphrase,
} from "../src/auth/crypto.js";
import {
  MAX_FAILED_ATTEMPTS,
  checkAuthRateLimit,
  clearAuthRateLimit,
  recordFailedAuthAttempt,
} from "../src/auth/rate-limit.js";
import { createSessionToken, verifySessionToken } from "../src/auth/session.js";
import { htmlToPlainText, validateGraphPath } from "../src/outlook/client.js";

function createMemoryKv(): KVNamespace {
  const store = new Map<string, string>();
  return {
    get: async (key: string) => store.get(key) ?? null,
    put: async (key: string, value: string) => {
      store.set(key, value);
    },
    delete: async (key: string) => {
      store.delete(key);
    },
  } as unknown as KVNamespace;
}

describe("crypto & passphrase verification", () => {
  it("fails closed when AUTH_PASSPHRASE is missing or blank", async () => {
    expect(() => requirePassphrase(undefined)).toThrow(MisconfiguredAuthError);
    expect(() => requirePassphrase("")).toThrow(MisconfiguredAuthError);
    expect(() => requirePassphrase("   ")).toThrow(MisconfiguredAuthError);
    await expect(verifyPassphrase("anything", undefined)).rejects.toThrow(
      MisconfiguredAuthError
    );
  });

  it("verifies passphrases in constant time", async () => {
    expect(await verifyPassphrase("correct-horse-battery", "correct-horse-battery")).toBe(
      true
    );
    expect(await verifyPassphrase("wrong-passphrase", "correct-horse-battery")).toBe(
      false
    );
    expect(await verifyPassphrase("correct-horse-batter", "correct-horse-battery")).toBe(
      false
    );
  });

  it("encrypts and decrypts Outlook vault payloads with AES-256-GCM", async () => {
    const secret = "super-secret-passphrase";
    const original = {
      clientId: "client-123",
      clientSecret: "secret-abc",
      refreshToken: "rt-xyz",
    };
    const encrypted1 = await encryptJson(original, secret);
    const encrypted2 = await encryptJson(original, secret);

    // Random IV ensures distinct ciphertexts
    expect(encrypted1).not.toBe(encrypted2);
    expect(encrypted1).not.toContain("secret-abc");

    const decrypted = await decryptJson<typeof original>(encrypted1, secret);
    expect(decrypted).toEqual(original);

    await expect(decryptJson(encrypted1, "different-passphrase")).rejects.toThrow();
  });
});

describe("signed admin session cookies", () => {
  it("creates and verifies HMAC-SHA256 session tokens and rejects tampering or expiry", async () => {
    const passphrase = "my-strong-passphrase";
    const now = 1_700_000_000;
    const token = await createSessionToken(passphrase, now);

    const verified = await verifySessionToken(token, passphrase, now + 60);
    expect(verified).toEqual({
      sub: "owner",
      iat: now,
      exp: now + 7 * 24 * 60 * 60,
    });

    // Tampered token fails
    const [payload, sig] = token.split(".");
    expect(await verifySessionToken(`${payload}x.${sig}`, passphrase, now + 60)).toBeNull();

    // Wrong passphrase fails
    expect(await verifySessionToken(token, "wrong-passphrase", now + 60)).toBeNull();

    // Expired token fails
    expect(
      await verifySessionToken(token, passphrase, now + 7 * 24 * 60 * 60 + 1)
    ).toBeNull();
  });
});

describe("IP brute-force rate limiting", () => {
  it("blocks after 5 failed attempts and resets on clear", async () => {
    const kv = createMemoryKv();
    const req = new Request("https://example.workers.dev/login", {
      headers: { "CF-Connecting-IP": "203.0.113.10" },
    });
    const baseTime = 1_700_000_000_000;

    for (let i = 1; i <= MAX_FAILED_ATTEMPTS; i++) {
      const status = await recordFailedAuthAttempt(kv, req, baseTime + i * 1000);
      expect(status.limited).toBe(i >= MAX_FAILED_ATTEMPTS);
    }

    const check = await checkAuthRateLimit(kv, req, baseTime + 10_000);
    expect(check.limited).toBe(true);
    expect(check.retryAfterSeconds).toBeGreaterThan(0);

    await clearAuthRateLimit(kv, req);
    const afterClear = await checkAuthRateLimit(kv, req, baseTime + 10_000);
    expect(afterClear.limited).toBe(false);
    expect(afterClear.remaining).toBe(MAX_FAILED_ATTEMPTS);
  });
});

describe("Graph client helpers", () => {
  it("validates allowed Graph paths and rejects traversal or external URLs", () => {
    expect(validateGraphPath("/me")).toBe("/me");
    expect(validateGraphPath("/me/messages")).toBe("/me/messages");
    expect(validateGraphPath("/$batch")).toBe("/$batch");
    expect(() => validateGraphPath("https://evil.example/me")).toThrow();
    expect(() => validateGraphPath("/users/other@example.com/messages")).toThrow();
    expect(() => validateGraphPath("/me/../users")).toThrow();
  });

  it("converts HTML email bodies into clean readable text", () => {
    const html = `<html><head><style>body{color:red}</style></head><body><p>Hello &amp; welcome!</p><div>Second line<br>Third line</div><script>alert(1)</script></body></html>`;
    expect(htmlToPlainText(html)).toBe("Hello & welcome!\nSecond line\nThird line");
  });
});
