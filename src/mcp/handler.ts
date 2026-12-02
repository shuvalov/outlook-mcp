import { codeMcpServer } from "@cloudflare/codemode/mcp";
import { WebStandardStreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/webStandardStreamableHttp.js";
import {
  insufficientScope,
  type OAuthResourceAuth,
} from "@cloudflare/workers-oauth-provider";
import type { AuthProps, Env } from "../types.js";
import { createOutlookUpstreamServer } from "../outlook/tools.js";
import { createCodeModeExecutor } from "./executor.js";

const OUTLOOK_CODEMODE_DESCRIPTION = `Execute JavaScript in an isolated sandbox to query and manage the user's personal Outlook.com mailbox via Microsoft Graph.

Available typed methods on \`codemode\`:
{{types}}

Rules:
- Write an async arrow function in plain JavaScript (NO TypeScript type annotations, interfaces, or generics).
- Compose multiple calls in a single script and return only the concise final result (filter/map/aggregate in code to keep responses compact).
- Use \`codemode.list_messages\` / \`codemode.search_messages\` to locate emails, then \`codemode.get_message\` or \`codemode.get_conversation\` for full text.
- Mutating or sending actions require the \`mcp:write\` scope.

{{example}}`;

interface AuthenticatedExecutionContext extends ExecutionContext<AuthProps | undefined> {
  auth?: OAuthResourceAuth;
}

export const mcpApiHandler = {
  async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const authCtx = ctx as AuthenticatedExecutionContext;
    const grantedScopes =
      authCtx.auth?.scope ?? authCtx.props?.scopes ?? ["mcp:read"];

    if (!grantedScopes.includes("mcp:read") && authCtx.auth) {
      return insufficientScope(authCtx.auth, ["mcp:read"]);
    }

    const upstream = createOutlookUpstreamServer(env, grantedScopes);
    const executor = createCodeModeExecutor(env);
    const codemodeServer = await codeMcpServer({
      server: upstream,
      executor,
      description: OUTLOOK_CODEMODE_DESCRIPTION,
    });

    const transport = new WebStandardStreamableHTTPServerTransport({
      sessionIdGenerator: undefined,
      enableJsonResponse: true,
    });

    await codemodeServer.connect(transport);
    try {
      return await transport.handleRequest(request);
    } finally {
      ctx.waitUntil(
        Promise.allSettled([transport.close(), codemodeServer.close()]).then(() => {})
      );
    }
  },
} satisfies Required<Pick<ExportedHandler<Env>, "fetch">>;
