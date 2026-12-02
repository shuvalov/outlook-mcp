import type { Env } from "../types.js";
import {
  isPassphraseConfigured,
  randomToken,
  timingSafeStringEqual,
  verifyPassphrase,
} from "../auth/crypto.js";
import {
  checkAuthRateLimit,
  clearAuthRateLimit,
  recordFailedAuthAttempt,
} from "../auth/rate-limit.js";
import {
  CSRF_COOKIE_NAME,
  SESSION_COOKIE_NAME,
  SESSION_TTL_SECONDS,
  buildClearCookieHeader,
  buildCookieHeader,
  createSessionToken,
  getAuthenticatedSession,
  parseCookies,
} from "../auth/session.js";
import { escapeHtml, renderPage, securityHeaders } from "./layout.js";

function renderLoginHtml(csrfToken: string, error?: string): string {
  const alert = error
    ? `<div class="alert alert-error">${escapeHtml(error)}</div>`
    : "";
  return renderPage({
    title: "Outlook MCP — Sign In",
    subtitle: "Enter your Worker passphrase to manage your personal Outlook.com connection.",
    maxWidth: "460px",
    body: `
      <div class="card">
        ${alert}
        <form method="post" action="/login">
          <input type="hidden" name="csrf_token" value="${escapeHtml(csrfToken)}">
          <label for="passphrase">Passphrase</label>
          <input
            id="passphrase"
            name="passphrase"
            type="password"
            autocomplete="current-password"
            required
            autofocus
            placeholder="Enter AUTH_PASSPHRASE"
          >
          <div class="actions">
            <button type="submit" class="btn btn-primary" style="width: 100%;">Sign In</button>
          </div>
        </form>
      </div>
    `,
  });
}

export async function handleLogin(request: Request, env: Env): Promise<Response> {
  if (!isPassphraseConfigured(env.AUTH_PASSPHRASE)) {
    return new Response("Server misconfigured: AUTH_PASSPHRASE secret is not set.", {
      status: 500,
      headers: { "Content-Type": "text/plain; charset=utf-8", "Cache-Control": "no-store" },
    });
  }

  if (request.method === "GET") {
    const existing = await getAuthenticatedSession(request, env.AUTH_PASSPHRASE);
    if (existing) {
      return Response.redirect(new URL("/", request.url).toString(), 302);
    }
    const csrfToken = randomToken(24);
    const headers = securityHeaders();
    headers.append(
      "Set-Cookie",
      buildCookieHeader(CSRF_COOKIE_NAME, csrfToken, {
        request,
        maxAgeSeconds: 600,
        path: "/login",
      })
    );
    return new Response(renderLoginHtml(csrfToken), { status: 200, headers });
  }

  if (request.method !== "POST") {
    return new Response("Method Not Allowed", { status: 405 });
  }

  const rate = await checkAuthRateLimit(env.OAUTH_KV, request);
  if (rate.limited) {
    return new Response("Too many failed attempts. Please wait 15 minutes and try again.", {
      status: 429,
      headers: {
        "Content-Type": "text/plain; charset=utf-8",
        "Retry-After": String(rate.retryAfterSeconds),
        "Cache-Control": "no-store",
      },
    });
  }

  const form = await request.formData();
  const submittedCsrf = String(form.get("csrf_token") ?? "");
  const submittedPassphrase = String(form.get("passphrase") ?? "");
  const cookieCsrf = parseCookies(request)[CSRF_COOKIE_NAME] ?? "";

  const csrfValid =
    submittedCsrf.length > 0 &&
    cookieCsrf.length > 0 &&
    (await timingSafeStringEqual(submittedCsrf, cookieCsrf));

  if (!csrfValid) {
    const nextCsrf = randomToken(24);
    const headers = securityHeaders();
    headers.append(
      "Set-Cookie",
      buildCookieHeader(CSRF_COOKIE_NAME, nextCsrf, {
        request,
        maxAgeSeconds: 600,
        path: "/login",
      })
    );
    return new Response(
      renderLoginHtml(nextCsrf, "Session verification failed. Please try signing in again."),
      { status: 403, headers }
    );
  }

  const valid = await verifyPassphrase(submittedPassphrase, env.AUTH_PASSPHRASE);
  if (!valid) {
    const updated = await recordFailedAuthAttempt(env.OAUTH_KV, request);
    if (updated.limited) {
      return new Response("Too many failed attempts. Please wait 15 minutes and try again.", {
        status: 429,
        headers: {
          "Content-Type": "text/plain; charset=utf-8",
          "Retry-After": String(updated.retryAfterSeconds),
          "Cache-Control": "no-store",
        },
      });
    }
    const nextCsrf = randomToken(24);
    const headers = securityHeaders();
    headers.append(
      "Set-Cookie",
      buildCookieHeader(CSRF_COOKIE_NAME, nextCsrf, {
        request,
        maxAgeSeconds: 600,
        path: "/login",
      })
    );
    return new Response(
      renderLoginHtml(
        nextCsrf,
        `Invalid passphrase (${updated.remaining} attempt${updated.remaining === 1 ? "" : "s"} remaining).`
      ),
      { status: 401, headers }
    );
  }

  await clearAuthRateLimit(env.OAUTH_KV, request);
  const sessionToken = await createSessionToken(env.AUTH_PASSPHRASE);
  const headers = new Headers({
    Location: new URL("/", request.url).toString(),
    "Cache-Control": "no-store",
  });
  headers.append(
    "Set-Cookie",
    buildCookieHeader(SESSION_COOKIE_NAME, sessionToken, {
      request,
      maxAgeSeconds: SESSION_TTL_SECONDS,
      path: "/",
    })
  );
  headers.append("Set-Cookie", buildClearCookieHeader(CSRF_COOKIE_NAME, request, "/login"));
  return new Response(null, { status: 302, headers });
}

export async function handleLogout(request: Request): Promise<Response> {
  if (request.method !== "POST") {
    return new Response("Method Not Allowed", { status: 405 });
  }
  const headers = new Headers({
    Location: new URL("/login", request.url).toString(),
    "Cache-Control": "no-store",
  });
  headers.append("Set-Cookie", buildClearCookieHeader(SESSION_COOKIE_NAME, request, "/"));
  return new Response(null, { status: 302, headers });
}
