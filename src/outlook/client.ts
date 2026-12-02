import type { Env } from "../types.js";
import { getValidOutlookAccessToken, refreshOutlookAccessToken } from "./oauth.js";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

const ALLOWED_GRAPH_PREFIXES = [
  "/me",
  "/$batch",
];

export interface GraphRequestOptions {
  method?: "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
  path: string;
  query?: Record<string, string | number | boolean | undefined>;
  body?: unknown;
  headers?: Record<string, string>;
}

/**
 * Strip HTML tags, scripts, styles, and decode common entities to produce clean
 * LLM-friendly plain text from HTML email bodies.
 */
export function htmlToPlainText(html: string): string {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<(?:br|\/p|\/div|\/tr|\/li|\/h[1-6])\b[^>]*>/gi, "\n")
    .replace(/<li\b[^>]*>/gi, "- ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/\r\n/g, "\n")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n[ \t]+/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .replace(/[ \t]{2,}/g, " ")
    .trim();
}

export function validateGraphPath(path: string): string {
  if (!path.startsWith("/")) {
    throw new Error("Graph API path must start with '/'.");
  }
  if (path.includes("..") || path.includes("://")) {
    throw new Error("Invalid Graph API path.");
  }
  const normalized = path.split("?")[0] ?? path;
  const allowed = ALLOWED_GRAPH_PREFIXES.some(
    (prefix) => normalized === prefix || normalized.startsWith(`${prefix}/`)
  );
  if (!allowed) {
    throw new Error(
      `Graph API path '${normalized}' is not allowed. Only /me/* and /$batch endpoints are permitted.`
    );
  }
  return path;
}

export class OutlookGraphClient {
  constructor(private readonly env: Env) {}

  async request<T = unknown>(options: GraphRequestOptions): Promise<T> {
    const safePath = validateGraphPath(options.path);
    const method = options.method ?? "GET";

    const url = new URL(`${GRAPH_BASE}${safePath}`);
    if (options.query) {
      for (const [key, value] of Object.entries(options.query)) {
        if (value !== undefined) {
          url.searchParams.set(key, String(value));
        }
      }
    }

    const doFetch = async (accessToken: string): Promise<Response> => {
      const headers = new Headers(options.headers);
      headers.set("Authorization", `Bearer ${accessToken}`);
      headers.set("Accept", "application/json");
      if (options.body !== undefined && !headers.has("Content-Type")) {
        headers.set("Content-Type", "application/json");
      }
      return fetch(url.toString(), {
        method,
        headers,
        body: options.body !== undefined ? JSON.stringify(options.body) : undefined,
      });
    };

    const { accessToken } = await getValidOutlookAccessToken(this.env);
    let response = await doFetch(accessToken);

    // Retry once on 401 by refreshing the Outlook token
    if (response.status === 401) {
      const refreshed = await refreshOutlookAccessToken(this.env);
      response = await doFetch(refreshed.accessToken);
    }

    if (response.status === 204 || response.status === 202) {
      return { ok: true, status: response.status } as T;
    }

    const contentType = response.headers.get("Content-Type") ?? "";
    const isJson = contentType.includes("application/json");
    const payload = isJson ? await response.json() : await response.text();

    if (!response.ok) {
      const errMsg =
        typeof payload === "object" &&
        payload !== null &&
        "error" in payload &&
        typeof (payload as { error?: { message?: string } }).error?.message === "string"
          ? (payload as { error: { message: string } }).error.message
          : typeof payload === "string"
            ? payload.slice(0, 300)
            : `HTTP ${response.status}`;
      throw new Error(`Microsoft Graph ${method} ${safePath} failed (${response.status}): ${errMsg}`);
    }

    return payload as T;
  }
}
