import { describe, expect, it } from "vitest";
import worker from "../src/index.js";
import type { Env } from "../src/types.js";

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
    list: async () => ({ keys: [], list_complete: true, cacheStatus: null }),
  } as unknown as KVNamespace;
}

const dummyCtx = {
  waitUntil: () => {},
  passThroughOnException: () => {},
} as unknown as ExecutionContext;

function makeEnv(passphrase?: string): Env {
  return {
    OAUTH_KV: createMemoryKv(),
    OAUTH_PROVIDER: {} as Env["OAUTH_PROVIDER"],
    AUTH_PASSPHRASE: passphrase,
  };
}

describe("Worker HTTP routing, discovery, and fail-closed auth", () => {
  it("fails closed with 500 on /login and / when AUTH_PASSPHRASE is missing", async () => {
    const env = makeEnv(undefined);
    const resLogin = await worker.fetch(
      new Request("https://outlook-mcp.example.workers.dev/login"),
      env,
      dummyCtx
    );
    expect(resLogin.status).toBe(500);

    const resRoot = await worker.fetch(
      new Request("https://outlook-mcp.example.workers.dev/"),
      env,
      dummyCtx
    );
    expect(resRoot.status).toBe(500);
  });

  it("redirects unauthenticated GET / to /login and allows login with valid passphrase + CSRF", async () => {
    const env = makeEnv("my-test-passphrase");
    const rootRes = await worker.fetch(
      new Request("https://outlook-mcp.example.workers.dev/"),
      env,
      dummyCtx
    );
    expect(rootRes.status).toBe(302);
    expect(rootRes.headers.get("Location")).toBe(
      "https://outlook-mcp.example.workers.dev/login"
    );

    // Fetch login page to get CSRF cookie & token
    const loginGet = await worker.fetch(
      new Request("https://outlook-mcp.example.workers.dev/login"),
      env,
      dummyCtx
    );
    expect(loginGet.status).toBe(200);
    const loginHtml = await loginGet.text();
    const csrfMatch = loginHtml.match(/name="csrf_token" value="([^"]+)"/);
    expect(csrfMatch).not.toBeNull();
    const csrfToken = csrfMatch![1]!;
    const setCookie = loginGet.headers.get("Set-Cookie") ?? "";
    const csrfCookie = setCookie.split(";")[0]!;

    // Submit valid passphrase
    const form = new URLSearchParams({
      csrf_token: csrfToken,
      passphrase: "my-test-passphrase",
    });
    const loginPost = await worker.fetch(
      new Request("https://outlook-mcp.example.workers.dev/login", {
        method: "POST",
        headers: {
          "Content-Type": "application/x-www-form-urlencoded",
          Cookie: csrfCookie,
        },
        body: form.toString(),
      }),
      env,
      dummyCtx
    );
    expect(loginPost.status).toBe(302);
    expect(loginPost.headers.get("Location")).toBe(
      "https://outlook-mcp.example.workers.dev/"
    );

    const sessionCookie = (loginPost.headers.get("Set-Cookie") ?? "").split(";")[0]!;
    expect(sessionCookie).toContain("outlook_mcp_session=");

    // Authenticated GET / renders Status UI
    const statusRes = await worker.fetch(
      new Request("https://outlook-mcp.example.workers.dev/", {
        headers: { Cookie: sessionCookie },
      }),
      env,
      dummyCtx
    );
    expect(statusRes.status).toBe(200);
    const statusHtml = await statusRes.text();
    expect(statusHtml).toContain("Outlook.com Code Mode MCP");
    expect(statusHtml).toContain("https://outlook-mcp.example.workers.dev/outlook/callback");
    expect(statusHtml).toContain("https://outlook-mcp.example.workers.dev/mcp");
  });

  it("returns 401 Bearer challenge on /mcp and serves dynamic-origin OAuth metadata", async () => {
    const env = makeEnv("my-test-passphrase");
    const mcpRes = await worker.fetch(
      new Request("https://fork-demo.example.workers.dev/mcp"),
      env,
      dummyCtx
    );
    expect(mcpRes.status).toBe(401);
    const wwwAuth = mcpRes.headers.get("WWW-Authenticate") ?? "";
    expect(wwwAuth).toContain(
      "https://fork-demo.example.workers.dev/.well-known/oauth-protected-resource/mcp"
    );

    const prmRes = await worker.fetch(
      new Request(
        "https://fork-demo.example.workers.dev/.well-known/oauth-protected-resource/mcp"
      ),
      env,
      dummyCtx
    );
    expect(prmRes.status).toBe(200);
    const prm = (await prmRes.json()) as {
      resource: string;
      authorization_servers: string[];
    };
    expect(prm.resource).toBe("https://fork-demo.example.workers.dev/mcp");
    expect(prm.authorization_servers).toEqual(["https://fork-demo.example.workers.dev"]);

    const asRes = await worker.fetch(
      new Request(
        "https://fork-demo.example.workers.dev/.well-known/oauth-authorization-server"
      ),
      env,
      dummyCtx
    );
    expect(asRes.status).toBe(200);
    const asMeta = (await asRes.json()) as {
      issuer: string;
      authorization_endpoint: string;
      token_endpoint: string;
      registration_endpoint: string;
      client_id_metadata_document_supported?: boolean;
    };
    expect(asMeta.issuer).toBe("https://fork-demo.example.workers.dev");
    expect(asMeta.authorization_endpoint).toBe(
      "https://fork-demo.example.workers.dev/authorize"
    );
    expect(asMeta.token_endpoint).toBe(
      "https://fork-demo.example.workers.dev/oauth/token"
    );
    expect(asMeta.registration_endpoint).toBe(
      "https://fork-demo.example.workers.dev/oauth/register"
    );
    expect(typeof asMeta.client_id_metadata_document_supported).toBe("boolean");
  });
});
