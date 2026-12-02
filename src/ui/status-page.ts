import type { Env } from "../types.js";
import { randomToken, timingSafeStringEqual } from "../auth/crypto.js";
import { buildCookieHeader, parseCookies } from "../auth/session.js";
import {
  clearOutlookAll,
  clearOutlookTokens,
  getOutlookCallbackUrl,
  getOutlookConfig,
  getOutlookTokens,
  saveOutlookConfig,
} from "../outlook/oauth.js";
import { OutlookGraphClient } from "../outlook/client.js";
import { getExecutorRuntimeKind } from "../mcp/executor.js";
import { escapeHtml, renderPage, securityHeaders } from "./layout.js";

const STATUS_CSRF_COOKIE = "outlook_mcp_status_csrf";

async function verifyStatusCsrf(request: Request, form: FormData): Promise<boolean> {
  const submitted = String(form.get("csrf_token") ?? "");
  const cookie = parseCookies(request)[STATUS_CSRF_COOKIE] ?? "";
  if (!submitted || !cookie) return false;
  return timingSafeStringEqual(submitted, cookie);
}

function formatRelativeTime(timestampMs: number): string {
  const diffSec = Math.round((timestampMs - Date.now()) / 1000);
  if (Math.abs(diffSec) < 60) return diffSec >= 0 ? `in ${diffSec}s` : `${-diffSec}s ago`;
  const diffMin = Math.round(diffSec / 60);
  if (Math.abs(diffMin) < 60) return diffMin >= 0 ? `in ${diffMin}m` : `${-diffMin}m ago`;
  const diffHr = Math.round(diffMin / 60);
  if (Math.abs(diffHr) < 48) return diffHr >= 0 ? `in ${diffHr}h` : `${-diffHr}h ago`;
  const diffDay = Math.round(diffHr / 24);
  return diffDay >= 0 ? `in ${diffDay}d` : `${-diffDay}d ago`;
}

export async function handleStatusPage(request: Request, env: Env): Promise<Response> {
  const url = new URL(request.url);
  const origin = url.origin;
  const mcpUrl = `${origin}/mcp`;
  const callbackUrl = getOutlookCallbackUrl(request);

  const [config, tokens] = await Promise.all([
    getOutlookConfig(env),
    getOutlookTokens(env),
  ]);

  const runtimeKind = getExecutorRuntimeKind(env);
  const statusMsg = url.searchParams.get("status");
  const errorMsg = url.searchParams.get("error");
  const testResult = url.searchParams.get("test");

  let banner = "";
  if (errorMsg) {
    const readable =
      errorMsg === "missing_config"
        ? "Save your Microsoft Entra Client ID and Client Secret first before connecting Outlook.com."
        : errorMsg === "csrf"
          ? "Security token expired. Please reload and submit the form again."
          : errorMsg;
    banner = `<div class="alert alert-error">${escapeHtml(readable)}</div>`;
  } else if (statusMsg === "connected") {
    banner = `<div class="alert alert-success">Outlook.com account connected and encrypted in Cloudflare KV.</div>`;
  } else if (statusMsg === "config_saved") {
    banner = `<div class="alert alert-success">Microsoft Entra app credentials encrypted and saved. Click <strong>Connect Outlook.com</strong> below to authorize your mailbox.</div>`;
  } else if (statusMsg === "disconnected") {
    banner = `<div class="alert alert-warn">Outlook.com tokens cleared.</div>`;
  } else if (testResult) {
    banner = `<div class="alert alert-success">${escapeHtml(testResult)}</div>`;
  }

  const isConnected = Boolean(tokens?.refreshToken);
  const tokenFresh = Boolean(tokens && Date.now() < tokens.expiresAt);
  const connectionBadge = isConnected
    ? tokenFresh
      ? `<span class="badge badge-ok">Connected</span>`
      : `<span class="badge badge-ok">Connected (auto-refreshes on use)</span>`
    : `<span class="badge badge-err">Not Connected</span>`;

  const csrfToken = randomToken(24);
  const headers = securityHeaders();
  headers.append(
    "Set-Cookie",
    buildCookieHeader(STATUS_CSRF_COOKIE, csrfToken, {
      request,
      maxAgeSeconds: 3600,
      path: "/",
    })
  );

  const mcpClientConfig = JSON.stringify(
    {
      mcpServers: {
        "outlook-personal": {
          url: mcpUrl,
        },
      },
    },
    null,
    2
  );

  const html = renderPage({
    title: "Outlook.com Code Mode MCP",
    subtitle: `Hosted on Cloudflare Workers • ${origin}`,
    body: `
      ${banner}

      <div class="card">
        <div class="header" style="margin-bottom: 12px;">
          <div>
            <h2 style="margin-bottom: 4px;">Connection Status</h2>
            ${connectionBadge}
          </div>
          <form method="post" action="/logout" style="margin: 0;">
            <button type="submit" class="btn">Sign Out</button>
          </form>
        </div>

        <div class="grid">
          <div class="metric">
            <div class="metric-label">Mailbox</div>
            <div class="metric-value">${escapeHtml(tokens?.email ?? "Not linked")}</div>
          </div>
          <div class="metric">
            <div class="metric-label">Account Name</div>
            <div class="metric-value">${escapeHtml(tokens?.displayName ?? "—")}</div>
          </div>
          <div class="metric">
            <div class="metric-label">Access Token</div>
            <div class="metric-value">${tokens ? (tokenFresh ? `Valid (${escapeHtml(formatRelativeTime(tokens.expiresAt))})` : "Refreshes on next call") : "—"}</div>
          </div>
          <div class="metric">
            <div class="metric-label">Code Mode Sandbox</div>
            <div class="metric-value">${runtimeKind === "dynamic-worker" ? "Dynamic Worker (Paid)" : "QuickJS-WASM (Free Tier)"}</div>
          </div>
        </div>

        <div class="actions" style="margin-top: 14px;">
          ${
            config
              ? `<a href="/outlook/connect" class="btn btn-primary">${isConnected ? "Reconnect Outlook.com" : "Connect Outlook.com"}</a>`
              : `<button type="button" class="btn btn-primary" disabled style="opacity: 0.5; cursor: not-allowed;">Save Entra Credentials First</button>`
          }
          ${
            isConnected
              ? `<form method="post" action="/outlook/test" style="margin: 0;">
                   <input type="hidden" name="csrf_token" value="${escapeHtml(csrfToken)}">
                   <button type="submit" class="btn">Test Mailbox Connection</button>
                 </form>
                 <form method="post" action="/outlook/disconnect" style="margin: 0;">
                   <input type="hidden" name="csrf_token" value="${escapeHtml(csrfToken)}">
                   <button type="submit" class="btn btn-danger">Disconnect Mailbox</button>
                 </form>`
              : ""
          }
        </div>
      </div>

      <div class="card">
        <h2>Microsoft Entra App Configuration</h2>
        <p class="muted">
          Register a free personal app in the
          <a href="https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade" target="_blank" rel="noopener noreferrer">Azure Portal → App registrations</a>:
        </p>
        <ol class="muted">
          <li>Click <strong>New registration</strong> and choose <strong>Personal Microsoft accounts only</strong>.</li>
          <li>Under <strong>Redirect URI</strong>, select platform <strong>Web</strong> and paste this exact URL:</li>
        </ol>
        <div class="code-box">
          <span>${escapeHtml(callbackUrl)}</span>
          <button type="button" class="btn" data-copy="${escapeHtml(callbackUrl)}">Copy</button>
        </div>
        <ol start="3" class="muted">
          <li>Under <strong>Certificates &amp; secrets</strong>, create a new <strong>Client secret</strong> and copy its <strong>Value</strong>.</li>
          <li>Paste the <strong>Application (client) ID</strong> and <strong>Client secret</strong> below (stored AES-256-GCM encrypted in <code>OAUTH_KV</code>).</li>
        </ol>

        <form method="post" action="/outlook/config">
          <input type="hidden" name="csrf_token" value="${escapeHtml(csrfToken)}">
          <label for="client_id">Application (Client) ID</label>
          <input
            id="client_id"
            name="client_id"
            type="text"
            required
            value="${escapeHtml(config?.clientId ?? "")}"
            placeholder="00000000-0000-0000-0000-000000000000"
          >
          <label for="client_secret">Client Secret Value ${config ? "(leave blank to keep existing)" : ""}</label>
          <input
            id="client_secret"
            name="client_secret"
            type="password"
            ${config ? "" : "required"}
            autocomplete="off"
            placeholder="${config ? "•••••••••••••••••••• (saved)" : "Enter Azure Client Secret Value"}"
          >
          <div class="actions">
            <button type="submit" class="btn btn-primary">Save Encrypted Credentials</button>
            ${
              config
                ? `<button type="submit" name="clear_all" value="1" class="btn btn-danger">Reset Config &amp; Tokens</button>`
                : ""
            }
          </div>
        </form>
      </div>

      <div class="card">
        <h2>Connect Your MCP Client</h2>
        <p class="muted">Point any OAuth 2.1-compatible MCP client (Claude, Cursor, Windsurf, etc.) at this Streamable HTTP endpoint:</p>
        <div class="code-box">
          <span>${escapeHtml(mcpUrl)}</span>
          <button type="button" class="btn" data-copy="${escapeHtml(mcpUrl)}">Copy URL</button>
        </div>
        <p class="muted">Example MCP client configuration:</p>
        <pre>${escapeHtml(mcpClientConfig)}</pre>
      </div>
    `,
  });

  return new Response(html, { status: 200, headers });
}

export async function handleSaveOutlookConfig(
  request: Request,
  env: Env
): Promise<Response> {
  if (request.method !== "POST") {
    return new Response("Method Not Allowed", { status: 405 });
  }
  const form = await request.formData();
  if (!(await verifyStatusCsrf(request, form))) {
    return Response.redirect(new URL("/?error=csrf", request.url).toString(), 302);
  }

  if (form.get("clear_all") === "1") {
    await clearOutlookAll(env);
    return Response.redirect(new URL("/?status=disconnected", request.url).toString(), 302);
  }

  const clientId = String(form.get("client_id") ?? "").trim();
  const submittedSecret = String(form.get("client_secret") ?? "").trim();
  const existing = await getOutlookConfig(env);
  const clientSecret = submittedSecret || existing?.clientSecret || "";

  if (!clientId || !clientSecret) {
    return Response.redirect(new URL("/?error=missing_config", request.url).toString(), 302);
  }

  await saveOutlookConfig(env, { clientId, clientSecret });
  return Response.redirect(new URL("/?status=config_saved", request.url).toString(), 302);
}

export async function handleOutlookDisconnect(
  request: Request,
  env: Env
): Promise<Response> {
  if (request.method !== "POST") {
    return new Response("Method Not Allowed", { status: 405 });
  }
  const form = await request.formData();
  if (!(await verifyStatusCsrf(request, form))) {
    return Response.redirect(new URL("/?error=csrf", request.url).toString(), 302);
  }
  await clearOutlookTokens(env);
  return Response.redirect(new URL("/?status=disconnected", request.url).toString(), 302);
}

export async function handleOutlookTest(
  request: Request,
  env: Env
): Promise<Response> {
  if (request.method !== "POST") {
    return new Response("Method Not Allowed", { status: 405 });
  }
  const form = await request.formData();
  if (!(await verifyStatusCsrf(request, form))) {
    return Response.redirect(new URL("/?error=csrf", request.url).toString(), 302);
  }

  try {
    const graph = new OutlookGraphClient(env);
    const [me, inbox] = await Promise.all([
      graph.request<{ displayName?: string; mail?: string; userPrincipalName?: string }>({
        path: "/me",
        query: { $select: "displayName,mail,userPrincipalName" },
      }),
      graph.request<{ unreadItemCount?: number; totalItemCount?: number }>({
        path: "/me/mailFolders/inbox",
        query: { $select: "unreadItemCount,totalItemCount" },
      }),
    ]);
    const email = me.mail || me.userPrincipalName || "Outlook account";
    const summary = `Verified ${email}: ${inbox.unreadItemCount ?? 0} unread / ${inbox.totalItemCount ?? 0} total messages in Inbox.`;
    const dest = new URL("/", request.url);
    dest.searchParams.set("test", summary);
    return Response.redirect(dest.toString(), 302);
  } catch (error) {
    const dest = new URL("/", request.url);
    const msg = error instanceof Error ? error.message : String(error);
    dest.searchParams.set("error", msg.slice(0, 200));
    return Response.redirect(dest.toString(), 302);
  }
}
