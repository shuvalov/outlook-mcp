import type { OAuthHelpers } from "@cloudflare/workers-oauth-provider";
import type { DynamicWorkerExecutorOptions } from "@cloudflare/codemode";

export interface Env {
  OAUTH_KV: KVNamespace;
  OAUTH_PROVIDER: OAuthHelpers;
  AUTH_PASSPHRASE?: string;
  /** Optional Workers Paid binding for DynamicWorkerExecutor. */
  LOADER?: DynamicWorkerExecutorOptions["loader"];
}

export interface AuthProps {
  userId: string;
  authenticatedAt: number;
  scopes: string[];
}

export interface OutlookAppConfig {
  clientId: string;
  clientSecret: string;
  updatedAt: number;
}

export interface OutlookTokenSet {
  accessToken: string;
  refreshToken: string;
  /** Epoch milliseconds when accessToken expires. */
  expiresAt: number;
  scope: string;
  email?: string;
  displayName?: string;
  updatedAt: number;
}

export interface AdminSessionPayload {
  sub: "owner";
  iat: number;
  exp: number;
}

export const MCP_SCOPES = ["mcp:read", "mcp:write", "offline_access"] as const;
export const MCP_REQUIRED_SCOPES = ["mcp:read", "mcp:write"] as const;

export const OUTLOOK_SCOPES = [
  "openid",
  "profile",
  "email",
  "offline_access",
  "User.Read",
  "Mail.ReadWrite",
  "Mail.Send",
] as const;

export const KV_KEYS = {
  outlookConfig: "outlook:config:v1",
  outlookTokens: "outlook:tokens:v1",
  rateLimitPrefix: "ratelimit:auth:",
  consentPrefix: "consent:tx:",
  outlookPkcePrefix: "outlook:pkce:",
} as const;
