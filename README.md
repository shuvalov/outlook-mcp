# Outlook.com Code Mode MCP Server (Cloudflare Workers)

A personal **Outlook.com** [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server hosted on **Cloudflare Workers**, powered by **Code Mode** (`@cloudflare/codemode`), a **Status & Setup Web UI**, and **single-passphrase OAuth 2.1** (`@cloudflare/workers-oauth-provider`) — engineered to deploy on a **Free Cloudflare account** with one click.

[![Deploy to Cloudflare](https://deploy.workers.cloudflare.com/button)](https://deploy.workers.cloudflare.com/?url=https://github.com/shuvalov/outlook-mcp)

---

## Quick 3-Step Install

1. **Click "Deploy to Cloudflare"** above — Cloudflare forks this repo, auto-provisions `OAUTH_KV`, and prompts you for a single secret: **`AUTH_PASSPHRASE`** (pick a strong passphrase and save it in your password manager).
2. **Open your Worker URL** (`https://<your-worker>.<your-subdomain>.workers.dev/`), sign in with `AUTH_PASSPHRASE`, paste your free personal Microsoft Entra **Client ID** & **Client Secret**, and click **Connect Outlook.com**.
3. **Paste your MCP URL** (`https://<your-worker>.<your-subdomain>.workers.dev/mcp`) into any OAuth-compatible MCP client (Claude, Cursor, Windsurf, etc.) and approve access with `AUTH_PASSPHRASE`.

---

## Features

- **Code Mode MCP (`/mcp`)**: Wraps curated Outlook Mail tools + a scoped `graph_request` helper using `@cloudflare/codemode/mcp` (`codeMcpServer`). Models write a single JavaScript async function that chains multiple mail operations, filters/aggregates results inside the sandbox, and returns only the final answer.
- **Free-Tier Compatible Sandbox**: Uses an isolated **QuickJS-NG WebAssembly** executor (`QuickJsWasmExecutor`) by default — zero outbound network, zero access to `env` or Outlook tokens, 32 MB memory cap, and 25s timeout. On a Workers Paid plan, uncomment `worker_loaders` in `wrangler.jsonc` to automatically switch to Cloudflare's native `DynamicWorkerExecutor`.
- **Single-Passphrase Auth (`AUTH_PASSPHRASE`)**:
  - Constant-time SHA-256 verification via `crypto.subtle.timingSafeEqual` (fails closed with HTTP `500` if unset).
  - IP-based brute-force rate limiting in `OAUTH_KV` (5 failed attempts / 15 minutes → `429 Too Many Requests`).
  - Full OAuth 2.1 MCP server with **Client ID Metadata Documents (CIMD)** (`clientIdMetadataDocumentEnabled: true` + `global_fetch_strictly_public`) and **Dynamic Client Registration** (`/oauth/register`), deriving canonical URLs dynamically from the incoming request origin.
  - Domain-separated HMAC-SHA256 signed session cookies (`HttpOnly; Secure; SameSite=Lax`, 7-day expiry) for the Status UI, and HKDF-derived **AES-256-GCM** encryption for Outlook credentials and OAuth tokens stored in `OAUTH_KV`.
- **Personal Outlook.com Mail Toolset**:
  - `get_profile`, `list_mail_folders`, `list_messages`, `search_messages`, `get_message` (HTML→clean text by default), `get_conversation`, `list_attachments`, `get_attachment`
  - `create_draft`, `update_draft`, `send_draft`, `send_mail`, `reply_message`, `forward_message`, `move_message`, `update_message`, `delete_message`
  - `graph_request` (scoped to `/me/*` and `/$batch`; non-`GET` requires `mcp:write`)

---

## Microsoft Entra App Registration (Personal Outlook.com)

1. Go to [Azure Portal → App registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) and click **New registration**.
2. Name it (e.g., `Personal Outlook MCP`) and select **Accounts in any organizational directory and personal Microsoft accounts** or **Personal Microsoft accounts only**.
3. Under **Redirect URI**, select **Web** and enter:
   ```text
   https://<your-worker>.<your-subdomain>.workers.dev/outlook/callback
   ```
   *(The Status UI also displays your exact callback URL with a one-click Copy button.)*
4. Go to **Certificates & secrets → Client secrets → New client secret** and copy the **Value**.
5. Copy the **Application (client) ID** from **Overview**, paste both into the Status UI, save, and click **Connect Outlook.com**.

---

## Local Development

```bash
npm install
cp .dev.vars.example .dev.vars
# Edit .dev.vars and set AUTH_PASSPHRASE=your-dev-passphrase
npx wrangler dev
```

Verify locally:
- **Status UI**: open `http://localhost:8787/` (redirects to `/login`)
- **MCP Protected Resource Metadata**:
  ```bash
  curl -i http://localhost:8787/mcp
  curl http://localhost:8787/.well-known/oauth-protected-resource/mcp
  curl http://localhost:8787/.well-known/oauth-authorization-server
  ```
- **Typecheck & Tests**:
  ```bash
  npm run typecheck
  npm test
  ```
