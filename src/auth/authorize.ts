import {
  AuthorizationError,
  CimdFetchError,
  type AuthRequest,
} from "@cloudflare/workers-oauth-provider";
import { KV_KEYS, MCP_SCOPES, type AuthProps, type Env } from "../types.js";
import {
  isPassphraseConfigured,
  randomToken,
  timingSafeStringEqual,
  verifyPassphrase,
} from "./crypto.js";
import {
  checkAuthRateLimit,
  clearAuthRateLimit,
  recordFailedAuthAttempt,
} from "./rate-limit.js";
import {
  buildClearCookieHeader,
  buildCookieHeader,
  parseCookies,
} from "./session.js";
import { escapeHtml, renderPage, securityHeaders } from "../ui/layout.js";

const CONSENT_COOKIE_NAME = "outlook_mcp_consent";
const CONSENT_TTL_SECONDS = 600;

interface StoredConsentTransaction {
  csrfToken: string;
  oauthRequest: AuthRequest;
  clientName: string;
  clientDomain?: string;
  redirectHost: string;
  redirectIsLoopback: boolean;
  requestedScopes: string[];
}

const SCOPE_LABELS: Record<string, string> = {
  "mcp:read": "Read Outlook mail folders, messages, threads, and attachments",
  "mcp:write": "Create drafts, send/reply/forward mail, and move or update messages",
  offline_access: "Stay connected across sessions using refresh tokens",
};

function isLoopbackHost(hostname: string): boolean {
  return hostname === "localhost" || hostname === "127.0.0.1" || hostname === "[::1]";
}

function extractCimdDomain(clientId: string): string | undefined {
  try {
    const parsed = new URL(clientId);
    if (parsed.protocol === "https:") return parsed.hostname;
  } catch {
    // Non-URL client_id (DCR or pre-registered)
  }
  return undefined;
}

function renderAuthorizeHtml(options: {
  txId: string;
  csrfToken: string;
  clientName: string;
  clientDomain?: string;
  redirectHost: string;
  redirectIsLoopback: boolean;
  scopes: string[];
  error?: string;
}): string {
  const alert = options.error
    ? `<div class="alert alert-error">${escapeHtml(options.error)}</div>`
    : "";

  const originNotice = options.clientDomain
    ? `Client metadata verified from <strong>${escapeHtml(options.clientDomain)}</strong>.`
    : "Self-registered MCP client (name is self-asserted).";

  const loopbackWarning = options.redirectIsLoopback
    ? `<div class="alert alert-warn"><strong>Local application redirect:</strong> Tokens will be sent to <code>${escapeHtml(options.redirectHost)}</code> on your device. Continue only if you initiated this sign-in locally.</div>`
    : "";

  const scopeCheckboxes = options.scopes
    .map((scope) => {
      const desc = SCOPE_LABELS[scope] ?? "Requested MCP scope";
      return `<label class="scope-item">
        <input type="checkbox" name="scope" value="${escapeHtml(scope)}" checked>
        <span><strong>${escapeHtml(scope)}</strong><br><span class="muted">${escapeHtml(desc)}</span></span>
      </label>`;
    })
    .join("\n");

  return renderPage({
    title: `Authorize ${options.clientName}`,
    subtitle: "Personal Outlook.com Code Mode MCP Server",
    maxWidth: "520px",
    body: `
      <div class="card">
        ${alert}
        <h2>Allow <strong>${escapeHtml(options.clientName)}</strong> to access your Outlook MCP?</h2>
        <p class="muted">${originNotice}<br>Redirect destination: <strong>${escapeHtml(options.redirectHost)}</strong></p>
        ${loopbackWarning}
        <form method="post" action="/authorize">
          <input type="hidden" name="tx" value="${escapeHtml(options.txId)}">
          <input type="hidden" name="csrf_token" value="${escapeHtml(options.csrfToken)}">
          <div class="scope-list">
            ${scopeCheckboxes}
          </div>
          <label for="passphrase">Worker Passphrase</label>
          <input
            id="passphrase"
            name="passphrase"
            type="password"
            autocomplete="current-password"
            placeholder="Enter AUTH_PASSPHRASE to approve"
          >
          <div class="actions">
            <button type="submit" name="decision" value="approve" class="btn btn-primary">Approve Access</button>
            <button type="submit" name="decision" value="deny" class="btn">Deny</button>
          </div>
        </form>
      </div>
    `,
  });
}

function renderLocalError(message: string, status = 400): Response {
  const html = renderPage({
    title: "Authorization Error",
    maxWidth: "480px",
    body: `<div class="card"><div class="alert alert-error">${escapeHtml(message)}</div><p class="muted">Close this tab and restart the connection from your MCP client.</p></div>`,
  });
  return new Response(html, { status, headers: securityHeaders() });
}

export async function handleAuthorize(request: Request, env: Env): Promise<Response> {
  if (!isPassphraseConfigured(env.AUTH_PASSPHRASE)) {
    return new Response("Server misconfigured: AUTH_PASSPHRASE secret is not set.", {
      status: 500,
      headers: { "Content-Type": "text/plain; charset=utf-8", "Cache-Control": "no-store" },
    });
  }

  if (request.method === "GET") {
    let oauthRequest: AuthRequest;
    try {
      oauthRequest = await env.OAUTH_PROVIDER.parseAuthRequest(request);
    } catch (error) {
      if (error instanceof AuthorizationError) {
        if (error.redirectUri) {
          const redirect = new URL(error.redirectUri);
          redirect.searchParams.set("error", error.code);
          redirect.searchParams.set("error_description", error.description);
          if (error.state) redirect.searchParams.set("state", error.state);
          if (error.issuer) redirect.searchParams.set("iss", error.issuer);
          return Response.redirect(redirect.toString(), 302);
        }
        return renderLocalError(error.description, 400);
      }
      if (error instanceof CimdFetchError) {
        return renderLocalError("Could not verify this MCP client's metadata document.", 400);
      }
      throw error;
    }

    const client = await env.OAUTH_PROVIDER.lookupClient(oauthRequest.clientId);
    if (!client) {
      return renderLocalError("Unknown OAuth client.", 400);
    }

    const redirectUrl = new URL(oauthRequest.redirectUri);
    const requestedScopes =
      oauthRequest.scope.length > 0
        ? oauthRequest.scope.filter((s) => (MCP_SCOPES as readonly string[]).includes(s))
        : ["mcp:read", "mcp:write"];
    const scopesToDisplay =
      requestedScopes.length > 0 ? requestedScopes : ["mcp:read", "mcp:write"];

    const txId = randomToken(24);
    const csrfToken = randomToken(24);
    const tx: StoredConsentTransaction = {
      csrfToken,
      oauthRequest,
      clientName: client.clientName ?? oauthRequest.clientId,
      clientDomain: extractCimdDomain(oauthRequest.clientId),
      redirectHost: redirectUrl.host,
      redirectIsLoopback: isLoopbackHost(redirectUrl.hostname),
      requestedScopes: scopesToDisplay,
    };

    await env.OAUTH_KV.put(`${KV_KEYS.consentPrefix}${txId}`, JSON.stringify(tx), {
      expirationTtl: CONSENT_TTL_SECONDS,
    });

    const headers = securityHeaders();
    headers.append(
      "Set-Cookie",
      buildCookieHeader(CONSENT_COOKIE_NAME, `${txId}.${csrfToken}`, {
        request,
        maxAgeSeconds: CONSENT_TTL_SECONDS,
        path: "/authorize",
      })
    );

    return new Response(
      renderAuthorizeHtml({
        txId,
        csrfToken,
        clientName: tx.clientName,
        clientDomain: tx.clientDomain,
        redirectHost: tx.redirectHost,
        redirectIsLoopback: tx.redirectIsLoopback,
        scopes: tx.requestedScopes,
      }),
      { status: 200, headers }
    );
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
  const txId = String(form.get("tx") ?? "");
  const submittedCsrf = String(form.get("csrf_token") ?? "");
  const decision = String(form.get("decision") ?? "");
  const submittedPassphrase = String(form.get("passphrase") ?? "");

  const cookieVal = parseCookies(request)[CONSENT_COOKIE_NAME] ?? "";
  const dotIdx = cookieVal.indexOf(".");
  const cookieTxId = dotIdx > 0 ? cookieVal.slice(0, dotIdx) : "";
  const cookieCsrf = dotIdx > 0 ? cookieVal.slice(dotIdx + 1) : "";

  const cookieMatchesForm =
    txId.length > 0 &&
    submittedCsrf.length > 0 &&
    (await timingSafeStringEqual(txId, cookieTxId)) &&
    (await timingSafeStringEqual(submittedCsrf, cookieCsrf));

  if (!cookieMatchesForm) {
    return renderLocalError("Invalid or expired authorization session (CSRF check failed).", 403);
  }

  const kvKey = `${KV_KEYS.consentPrefix}${txId}`;
  const rawTx = await env.OAUTH_KV.get(kvKey);
  if (!rawTx) {
    return renderLocalError("Authorization request expired. Please start again from your MCP client.", 400);
  }
  const tx = JSON.parse(rawTx) as StoredConsentTransaction;
  if (!(await timingSafeStringEqual(tx.csrfToken, submittedCsrf))) {
    return renderLocalError("CSRF verification failed.", 403);
  }

  if (decision === "deny") {
    await env.OAUTH_KV.delete(kvKey);
    const redirect = new URL(tx.oauthRequest.redirectUri);
    redirect.searchParams.set("error", "access_denied");
    redirect.searchParams.set("error_description", "The user denied the authorization request.");
    if (tx.oauthRequest.state) redirect.searchParams.set("state", tx.oauthRequest.state);
    if (tx.oauthRequest.issuer) redirect.searchParams.set("iss", tx.oauthRequest.issuer);
    const headers = new Headers({ Location: redirect.toString(), "Cache-Control": "no-store" });
    headers.append("Set-Cookie", buildClearCookieHeader(CONSENT_COOKIE_NAME, request, "/authorize"));
    return new Response(null, { status: 302, headers });
  }

  const passphraseOk = await verifyPassphrase(submittedPassphrase, env.AUTH_PASSPHRASE);
  if (!passphraseOk) {
    const updated = await recordFailedAuthAttempt(env.OAUTH_KV, request);
    if (updated.limited) {
      await env.OAUTH_KV.delete(kvKey);
      return new Response("Too many failed attempts. Please wait 15 minutes and try again.", {
        status: 429,
        headers: {
          "Content-Type": "text/plain; charset=utf-8",
          "Retry-After": String(updated.retryAfterSeconds),
          "Cache-Control": "no-store",
        },
      });
    }
    return new Response(
      renderAuthorizeHtml({
        txId,
        csrfToken: tx.csrfToken,
        clientName: tx.clientName,
        clientDomain: tx.clientDomain,
        redirectHost: tx.redirectHost,
        redirectIsLoopback: tx.redirectIsLoopback,
        scopes: tx.requestedScopes,
        error: `Invalid passphrase (${updated.remaining} attempt${updated.remaining === 1 ? "" : "s"} remaining).`,
      }),
      { status: 401, headers: securityHeaders() }
    );
  }

  await clearAuthRateLimit(env.OAUTH_KV, request);
  await env.OAUTH_KV.delete(kvKey);

  const selectedScopes = form
    .getAll("scope")
    .map(String)
    .filter((s) => (MCP_SCOPES as readonly string[]).includes(s));
  const grantedScopes = selectedScopes.length > 0 ? selectedScopes : ["mcp:read"];

  const props: AuthProps = {
    userId: "owner",
    authenticatedAt: Date.now(),
    scopes: grantedScopes,
  };

  const { redirectTo } = await env.OAUTH_PROVIDER.completeAuthorization({
    request: tx.oauthRequest,
    userId: "owner",
    metadata: {
      clientName: tx.clientName,
      approvedAt: Date.now(),
    },
    scope: grantedScopes,
    props,
  });

  const headers = new Headers({ Location: redirectTo, "Cache-Control": "no-store" });
  headers.append("Set-Cookie", buildClearCookieHeader(CONSENT_COOKIE_NAME, request, "/authorize"));
  return new Response(null, { status: 302, headers });
}
