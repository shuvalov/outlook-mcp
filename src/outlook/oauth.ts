import {
  KV_KEYS,
  OUTLOOK_SCOPES,
  type Env,
  type OutlookAppConfig,
  type OutlookTokenSet,
} from "../types.js";
import {
  decryptJson,
  encryptJson,
  randomToken,
  sha256Base64Url,
  timingSafeStringEqual,
} from "../auth/crypto.js";
import {
  buildClearCookieHeader,
  buildCookieHeader,
  parseCookies,
} from "../auth/session.js";

export const MS_AUTHORIZE_URL =
  "https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize";
export const MS_TOKEN_URL =
  "https://login.microsoftonline.com/consumers/oauth2/v2.0/token";
export const GRAPH_ME_URL = "https://graph.microsoft.com/v1.0/me";

const OUTLOOK_STATE_COOKIE = "outlook_oauth_state";
const PKCE_TTL_SECONDS = 600;

interface StoredPkceState {
  state: string;
  codeVerifier: string;
  redirectUri: string;
}

interface MicrosoftTokenResponse {
  token_type: string;
  scope?: string;
  expires_in: number;
  access_token: string;
  refresh_token?: string;
  error?: string;
  error_description?: string;
}

export async function getOutlookConfig(env: Env): Promise<OutlookAppConfig | null> {
  const raw = await env.OAUTH_KV.get(KV_KEYS.outlookConfig);
  if (!raw) return null;
  try {
    return await decryptJson<OutlookAppConfig>(raw, env.AUTH_PASSPHRASE);
  } catch {
    return null;
  }
}

export async function saveOutlookConfig(
  env: Env,
  config: { clientId: string; clientSecret: string }
): Promise<OutlookAppConfig> {
  const record: OutlookAppConfig = {
    clientId: config.clientId.trim(),
    clientSecret: config.clientSecret.trim(),
    updatedAt: Date.now(),
  };
  const encrypted = await encryptJson(record, env.AUTH_PASSPHRASE);
  await env.OAUTH_KV.put(KV_KEYS.outlookConfig, encrypted);
  return record;
}

export async function getOutlookTokens(env: Env): Promise<OutlookTokenSet | null> {
  const raw = await env.OAUTH_KV.get(KV_KEYS.outlookTokens);
  if (!raw) return null;
  try {
    return await decryptJson<OutlookTokenSet>(raw, env.AUTH_PASSPHRASE);
  } catch {
    return null;
  }
}

export async function saveOutlookTokens(
  env: Env,
  tokens: OutlookTokenSet
): Promise<void> {
  const encrypted = await encryptJson(tokens, env.AUTH_PASSPHRASE);
  await env.OAUTH_KV.put(KV_KEYS.outlookTokens, encrypted);
}

export async function clearOutlookTokens(env: Env): Promise<void> {
  await env.OAUTH_KV.delete(KV_KEYS.outlookTokens);
}

export async function clearOutlookAll(env: Env): Promise<void> {
  await Promise.all([
    env.OAUTH_KV.delete(KV_KEYS.outlookTokens),
    env.OAUTH_KV.delete(KV_KEYS.outlookConfig),
  ]);
}

export function getOutlookCallbackUrl(request: Request): string {
  const origin = new URL(request.url).origin;
  return `${origin}/outlook/callback`;
}

export async function handleOutlookConnect(request: Request, env: Env): Promise<Response> {
  const config = await getOutlookConfig(env);
  if (!config || !config.clientId || !config.clientSecret) {
    return Response.redirect(new URL("/?error=missing_config", request.url).toString(), 302);
  }

  const state = randomToken(24);
  const codeVerifier = randomToken(48);
  const codeChallenge = await sha256Base64Url(codeVerifier);
  const redirectUri = getOutlookCallbackUrl(request);

  const stored: StoredPkceState = {
    state,
    codeVerifier,
    redirectUri,
  };
  await env.OAUTH_KV.put(
    `${KV_KEYS.outlookPkcePrefix}${state}`,
    JSON.stringify(stored),
    { expirationTtl: PKCE_TTL_SECONDS }
  );

  const authUrl = new URL(MS_AUTHORIZE_URL);
  authUrl.searchParams.set("client_id", config.clientId);
  authUrl.searchParams.set("response_type", "code");
  authUrl.searchParams.set("redirect_uri", redirectUri);
  authUrl.searchParams.set("response_mode", "query");
  authUrl.searchParams.set("scope", OUTLOOK_SCOPES.join(" "));
  authUrl.searchParams.set("state", state);
  authUrl.searchParams.set("code_challenge", codeChallenge);
  authUrl.searchParams.set("code_challenge_method", "S256");
  authUrl.searchParams.set("prompt", "select_account");

  const headers = new Headers({
    Location: authUrl.toString(),
    "Cache-Control": "no-store",
  });
  headers.append(
    "Set-Cookie",
    buildCookieHeader(OUTLOOK_STATE_COOKIE, state, {
      request,
      maxAgeSeconds: PKCE_TTL_SECONDS,
      path: "/outlook/callback",
    })
  );
  return new Response(null, { status: 302, headers });
}

export async function handleOutlookCallback(request: Request, env: Env): Promise<Response> {
  const url = new URL(request.url);
  const clearStateCookie = buildClearCookieHeader(
    OUTLOOK_STATE_COOKIE,
    request,
    "/outlook/callback"
  );

  const redirectWithParam = (key: string, value: string): Response => {
    const dest = new URL("/", request.url);
    dest.searchParams.set(key, value);
    const headers = new Headers({ Location: dest.toString(), "Cache-Control": "no-store" });
    headers.append("Set-Cookie", clearStateCookie);
    return new Response(null, { status: 302, headers });
  };

  const error = url.searchParams.get("error");
  if (error) {
    const desc = url.searchParams.get("error_description") ?? error;
    return redirectWithParam("error", `Microsoft sign-in failed: ${desc.slice(0, 180)}`);
  }

  const code = url.searchParams.get("code") ?? "";
  const state = url.searchParams.get("state") ?? "";
  const cookieState = parseCookies(request)[OUTLOOK_STATE_COOKIE] ?? "";

  if (
    !code ||
    !state ||
    !cookieState ||
    !(await timingSafeStringEqual(state, cookieState))
  ) {
    return redirectWithParam("error", "Invalid or expired Microsoft OAuth state.");
  }

  const pkceKey = `${KV_KEYS.outlookPkcePrefix}${state}`;
  const rawPkce = await env.OAUTH_KV.get(pkceKey);
  await env.OAUTH_KV.delete(pkceKey);

  if (!rawPkce) {
    return redirectWithParam("error", "Microsoft OAuth session expired. Please try again.");
  }
  const pkce = JSON.parse(rawPkce) as StoredPkceState;

  const config = await getOutlookConfig(env);
  if (!config) {
    return redirectWithParam("error", "Outlook Entra app configuration not found.");
  }

  const tokenBody = new URLSearchParams({
    client_id: config.clientId,
    client_secret: config.clientSecret,
    grant_type: "authorization_code",
    code,
    redirect_uri: pkce.redirectUri,
    code_verifier: pkce.codeVerifier,
    scope: OUTLOOK_SCOPES.join(" "),
  });

  const tokenRes = await fetch(MS_TOKEN_URL, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: tokenBody.toString(),
  });

  const tokenData = (await tokenRes.json()) as MicrosoftTokenResponse;
  if (!tokenRes.ok || !tokenData.access_token) {
    const reason = tokenData.error_description ?? tokenData.error ?? `HTTP ${tokenRes.status}`;
    return redirectWithParam("error", `Token exchange failed: ${reason.slice(0, 180)}`);
  }

  if (!tokenData.refresh_token) {
    return redirectWithParam(
      "error",
      "Microsoft did not return a refresh token. Ensure offline_access is permitted."
    );
  }

  let email: string | undefined;
  let displayName: string | undefined;
  try {
    const meRes = await fetch(`${GRAPH_ME_URL}?$select=displayName,mail,userPrincipalName`, {
      headers: { Authorization: `Bearer ${tokenData.access_token}` },
    });
    if (meRes.ok) {
      const me = (await meRes.json()) as {
        displayName?: string;
        mail?: string;
        userPrincipalName?: string;
      };
      displayName = me.displayName;
      email = me.mail || me.userPrincipalName;
    }
  } catch {
    // Non-fatal; profile can be fetched later
  }

  const now = Date.now();
  const tokens: OutlookTokenSet = {
    accessToken: tokenData.access_token,
    refreshToken: tokenData.refresh_token,
    expiresAt: now + Math.max(60, tokenData.expires_in - 60) * 1000,
    scope: tokenData.scope ?? OUTLOOK_SCOPES.join(" "),
    email,
    displayName,
    updatedAt: now,
  };
  await saveOutlookTokens(env, tokens);

  return redirectWithParam("status", "connected");
}

export async function refreshOutlookAccessToken(env: Env): Promise<OutlookTokenSet> {
  const [config, existing] = await Promise.all([
    getOutlookConfig(env),
    getOutlookTokens(env),
  ]);
  if (!config) {
    throw new Error(
      "Outlook Entra app is not configured. Open the Status UI to enter your Client ID and Client Secret."
    );
  }
  if (!existing || !existing.refreshToken) {
    throw new Error(
      "Outlook account is not connected. Open the Status UI and click 'Connect Outlook.com'."
    );
  }

  const body = new URLSearchParams({
    client_id: config.clientId,
    client_secret: config.clientSecret,
    grant_type: "refresh_token",
    refresh_token: existing.refreshToken,
    scope: OUTLOOK_SCOPES.join(" "),
  });

  const res = await fetch(MS_TOKEN_URL, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: body.toString(),
  });

  const data = (await res.json()) as MicrosoftTokenResponse;
  if (!res.ok || !data.access_token) {
    const reason = data.error_description ?? data.error ?? `HTTP ${res.status}`;
    throw new Error(
      `Failed to refresh Outlook token (${reason}). Reconnect your account in the Status UI.`
    );
  }

  const now = Date.now();
  const updated: OutlookTokenSet = {
    accessToken: data.access_token,
    refreshToken: data.refresh_token ?? existing.refreshToken,
    expiresAt: now + Math.max(60, data.expires_in - 60) * 1000,
    scope: data.scope ?? existing.scope,
    email: existing.email,
    displayName: existing.displayName,
    updatedAt: now,
  };
  await saveOutlookTokens(env, updated);
  return updated;
}

export async function getValidOutlookAccessToken(env: Env): Promise<{
  accessToken: string;
  tokens: OutlookTokenSet;
}> {
  const existing = await getOutlookTokens(env);
  if (!existing) {
    throw new Error(
      "Outlook account is not connected. Open the Status UI and click 'Connect Outlook.com'."
    );
  }
  if (Date.now() < existing.expiresAt - 60_000) {
    return { accessToken: existing.accessToken, tokens: existing };
  }
  const refreshed = await refreshOutlookAccessToken(env);
  return { accessToken: refreshed.accessToken, tokens: refreshed };
}
