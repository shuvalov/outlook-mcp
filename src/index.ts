import { OAuthProvider } from "@cloudflare/workers-oauth-provider";
import { MCP_REQUIRED_SCOPES, MCP_SCOPES, type Env } from "./types.js";
import { isPassphraseConfigured } from "./auth/crypto.js";
import { getAuthenticatedSession } from "./auth/session.js";
import { handleAuthorize } from "./auth/authorize.js";
import { handleLogin, handleLogout } from "./ui/login-page.js";
import {
  handleOutlookDisconnect,
  handleOutlookTest,
  handleSaveOutlookConfig,
  handleStatusPage,
} from "./ui/status-page.js";
import { handleOutlookCallback, handleOutlookConnect } from "./outlook/oauth.js";
import { mcpApiHandler } from "./mcp/handler.js";

const defaultHandler: ExportedHandler<Env> = {
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    const { pathname } = url;

    // MCP OAuth 2.1 authorization endpoint (handles its own fail-closed + passphrase + CSRF checks)
    if (pathname === "/authorize") {
      return handleAuthorize(request, env);
    }

    // Admin login & logout endpoints
    if (pathname === "/login") {
      return handleLogin(request, env);
    }
    if (pathname === "/logout") {
      return handleLogout(request);
    }

    // Fail closed if AUTH_PASSPHRASE is missing/empty
    if (!isPassphraseConfigured(env.AUTH_PASSPHRASE)) {
      return new Response("Server misconfigured: AUTH_PASSPHRASE secret is not set.", {
        status: 500,
        headers: { "Content-Type": "text/plain; charset=utf-8", "Cache-Control": "no-store" },
      });
    }

    // Require signed admin session cookie for all status & Outlook management routes
    const session = await getAuthenticatedSession(request, env.AUTH_PASSPHRASE);
    if (!session) {
      return Response.redirect(new URL("/login", request.url).toString(), 302);
    }

    if (pathname === "/" && request.method === "GET") {
      return handleStatusPage(request, env);
    }
    if (pathname === "/outlook/config" && request.method === "POST") {
      return handleSaveOutlookConfig(request, env);
    }
    if (pathname === "/outlook/connect" && request.method === "GET") {
      return handleOutlookConnect(request, env);
    }
    if (pathname === "/outlook/callback" && request.method === "GET") {
      return handleOutlookCallback(request, env);
    }
    if (pathname === "/outlook/disconnect" && request.method === "POST") {
      return handleOutlookDisconnect(request, env);
    }
    if (pathname === "/outlook/test" && request.method === "POST") {
      return handleOutlookTest(request, env);
    }

    return new Response("Not Found", { status: 404 });
  },
};

const providersByOrigin = new Map<string, OAuthProvider<Env>>();

/**
 * Lazily construct an OAuthProvider keyed by canonical request origin so every
 * *.workers.dev fork and local wrangler dev server works with zero hardcoded hostnames.
 */
export function getOAuthProviderForOrigin(origin: string): OAuthProvider<Env> {
  const canonicalOrigin = origin.toLowerCase();
  let provider = providersByOrigin.get(canonicalOrigin);
  if (!provider) {
    provider = new OAuthProvider<Env>({
      apiRoute: "/mcp",
      apiHandler: mcpApiHandler,
      defaultHandler,
      authorizeEndpoint: "/authorize",
      tokenEndpoint: "/oauth/token",
      clientRegistrationEndpoint: "/oauth/register",
      clientIdMetadataDocumentEnabled: true,
      allowPrivateUseRedirectUris: true,
      scopesSupported: [...MCP_SCOPES],
      requiredScopes: [...MCP_REQUIRED_SCOPES],
      resourceMetadata: {
        resource: `${canonicalOrigin}/mcp`,
        authorization_servers: [canonicalOrigin],
        resource_name: "Personal Outlook.com Code Mode MCP",
      },
    });
    providersByOrigin.set(canonicalOrigin, provider);
  }
  return provider;
}

export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const origin = new URL(request.url).origin;
    const provider = getOAuthProviderForOrigin(origin);
    return provider.fetch(request, env, ctx);
  },
} satisfies ExportedHandler<Env>;
