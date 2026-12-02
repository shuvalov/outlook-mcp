import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import type { Env } from "../types.js";
import { OutlookGraphClient, htmlToPlainText } from "./client.js";

const MESSAGE_SUMMARY_SELECT = [
  "id",
  "conversationId",
  "subject",
  "from",
  "toRecipients",
  "ccRecipients",
  "receivedDateTime",
  "sentDateTime",
  "isRead",
  "isDraft",
  "importance",
  "flag",
  "hasAttachments",
  "categories",
  "bodyPreview",
  "parentFolderId",
  "webLink",
].join(",");

const MESSAGE_FULL_SELECT = `${MESSAGE_SUMMARY_SELECT},body,replyTo,internetMessageId`;

function formatRecipients(addresses?: string[]): Array<{ emailAddress: { address: string } }> {
  if (!addresses) return [];
  return addresses
    .map((addr) => addr.trim())
    .filter(Boolean)
    .map((address) => ({ emailAddress: { address } }));
}

function toJsonResult(value: unknown) {
  return {
    content: [
      {
        type: "text" as const,
        text: JSON.stringify(value),
      },
    ],
  };
}

function assertWriteScope(grantedScopes: string[]): void {
  if (!grantedScopes.includes("mcp:write")) {
    throw new Error(
      "Insufficient scope: this operation requires the 'mcp:write' scope. Re-authorize your MCP client with write permissions."
    );
  }
}

interface GraphMessage {
  id: string;
  conversationId?: string;
  subject?: string;
  from?: { emailAddress?: { name?: string; address?: string } };
  toRecipients?: Array<{ emailAddress?: { name?: string; address?: string } }>;
  ccRecipients?: Array<{ emailAddress?: { name?: string; address?: string } }>;
  receivedDateTime?: string;
  sentDateTime?: string;
  isRead?: boolean;
  isDraft?: boolean;
  importance?: string;
  flag?: { flagStatus?: string };
  hasAttachments?: boolean;
  categories?: string[];
  bodyPreview?: string;
  parentFolderId?: string;
  webLink?: string;
  body?: { contentType?: string; content?: string };
  internetMessageHeaders?: Array<{ name: string; value: string }>;
}

function formatMessageBody(
  msg: GraphMessage,
  format: "text" | "html" | "both"
): Record<string, unknown> {
  const { body, ...rest } = msg;
  if (!body?.content) return rest;
  const isHtml = (body.contentType ?? "").toLowerCase() === "html";
  if (format === "html") {
    return { ...rest, bodyHtml: body.content };
  }
  if (format === "both") {
    return {
      ...rest,
      bodyText: isHtml ? htmlToPlainText(body.content) : body.content,
      bodyHtml: body.content,
    };
  }
  return {
    ...rest,
    bodyText: isHtml ? htmlToPlainText(body.content) : body.content,
  };
}

export function createOutlookUpstreamServer(env: Env, grantedScopes: string[]): McpServer {
  const graph = new OutlookGraphClient(env);
  const server = new McpServer({
    name: "outlook-personal-mail",
    version: "1.0.0",
  });

  server.registerTool(
    "get_profile",
    {
      description: "Get the connected personal Outlook.com profile and inbox unread/total counts.",
      inputSchema: {},
    },
    async () => {
      const [me, inbox] = await Promise.all([
        graph.request<{ displayName?: string; mail?: string; userPrincipalName?: string; id?: string }>({
          path: "/me",
          query: { $select: "id,displayName,mail,userPrincipalName" },
        }),
        graph.request<{ displayName?: string; unreadItemCount?: number; totalItemCount?: number }>({
          path: "/me/mailFolders/inbox",
          query: { $select: "id,displayName,unreadItemCount,totalItemCount" },
        }),
      ]);
      return toJsonResult({
        user: {
          id: me.id,
          displayName: me.displayName,
          email: me.mail || me.userPrincipalName,
        },
        inbox,
      });
    }
  );

  server.registerTool(
    "list_mail_folders",
    {
      description: "List Outlook mail folders with unread and total item counts.",
      inputSchema: {
        parentFolderId: z.string().optional().describe("Optional parent folder ID to list child folders"),
        includeHidden: z.boolean().optional().describe("Include hidden folders (default false)"),
        top: z.number().int().min(1).max(100).optional().describe("Max folders to return (default 50)"),
      },
    },
    async ({ parentFolderId, includeHidden, top }) => {
      const path = parentFolderId
        ? `/me/mailFolders/${encodeURIComponent(parentFolderId)}/childFolders`
        : "/me/mailFolders";
      const data = await graph.request<{ value: unknown[] }>({
        path,
        query: {
          $top: top ?? 50,
          includeHiddenFolders: includeHidden ? "true" : undefined,
          $select: "id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount",
        },
      });
      return toJsonResult(data.value ?? []);
    }
  );

  server.registerTool(
    "list_messages",
    {
      description:
        "List email message summaries (without full HTML bodies) from the mailbox or a specific folder (e.g., 'inbox', 'drafts', 'sentitems', 'archive', 'deleteditems', or a folder ID).",
      inputSchema: {
        folderId: z.string().optional().describe("Well-known folder name or folder ID (default: all messages)"),
        unreadOnly: z.boolean().optional().describe("If true, return only unread messages"),
        filter: z.string().optional().describe("Optional OData $filter expression"),
        orderBy: z.string().optional().describe("OData $orderby (default: 'receivedDateTime desc')"),
        top: z.number().int().min(1).max(100).optional().describe("Max messages to return (default 25)"),
        skip: z.number().int().min(0).optional().describe("Number of messages to skip for pagination"),
      },
    },
    async ({ folderId, unreadOnly, filter, orderBy, top, skip }) => {
      const path = folderId
        ? `/me/mailFolders/${encodeURIComponent(folderId)}/messages`
        : "/me/messages";
      const filters: string[] = [];
      if (unreadOnly) filters.push("isRead eq false");
      if (filter) filters.push(`(${filter})`);

      const data = await graph.request<{ value: unknown[]; "@odata.nextLink"?: string }>({
        path,
        query: {
          $select: MESSAGE_SUMMARY_SELECT,
          $top: top ?? 25,
          $skip: skip,
          $filter: filters.length > 0 ? filters.join(" and ") : undefined,
          $orderby: orderBy ?? "receivedDateTime desc",
        },
      });
      return toJsonResult({
        messages: data.value ?? [],
        hasMore: Boolean(data["@odata.nextLink"]),
      });
    }
  );

  server.registerTool(
    "search_messages",
    {
      description:
        "Full-text search across Outlook messages using KQL (e.g. 'from:alice invoice', 'subject:flight', or plain keywords).",
      inputSchema: {
        query: z.string().min(1).describe("Search query string"),
        folderId: z.string().optional().describe("Optional folder ID or well-known name to restrict search"),
        top: z.number().int().min(1).max(100).optional().describe("Max messages to return (default 25)"),
      },
    },
    async ({ query, folderId, top }) => {
      const path = folderId
        ? `/me/mailFolders/${encodeURIComponent(folderId)}/messages`
        : "/me/messages";
      const escaped = query.replace(/"/g, '\\"');
      const data = await graph.request<{ value: unknown[]; "@odata.nextLink"?: string }>({
        path,
        query: {
          $search: `"${escaped}"`,
          $select: MESSAGE_SUMMARY_SELECT,
          $top: top ?? 25,
        },
        headers: {
          ConsistencyLevel: "eventual",
        },
      });
      return toJsonResult({
        messages: data.value ?? [],
        hasMore: Boolean(data["@odata.nextLink"]),
      });
    }
  );

  server.registerTool(
    "get_message",
    {
      description: "Get a full email message by ID, converting HTML bodies to clean plain text by default.",
      inputSchema: {
        messageId: z.string().min(1).describe("Outlook message ID"),
        format: z
          .enum(["text", "html", "both"])
          .optional()
          .describe("Body format: 'text' (default), 'html', or 'both'"),
        includeHeaders: z.boolean().optional().describe("Include internetMessageHeaders (default false)"),
      },
    },
    async ({ messageId, format, includeHeaders }) => {
      const select = includeHeaders
        ? `${MESSAGE_FULL_SELECT},internetMessageHeaders`
        : MESSAGE_FULL_SELECT;
      const msg = await graph.request<GraphMessage>({
        path: `/me/messages/${encodeURIComponent(messageId)}`,
        query: { $select: select },
      });
      return toJsonResult(formatMessageBody(msg, format ?? "text"));
    }
  );

  server.registerTool(
    "get_conversation",
    {
      description: "Get all messages belonging to a conversationId, sorted chronologically with cleaned text bodies.",
      inputSchema: {
        conversationId: z.string().min(1).describe("Outlook conversationId"),
        top: z.number().int().min(1).max(50).optional().describe("Max messages in thread (default 25)"),
      },
    },
    async ({ conversationId, top }) => {
      const escaped = conversationId.replace(/'/g, "''");
      const data = await graph.request<{ value: GraphMessage[] }>({
        path: "/me/messages",
        query: {
          $filter: `conversationId eq '${escaped}'`,
          $select: MESSAGE_FULL_SELECT,
          $top: top ?? 25,
        },
      });
      const messages = (data.value ?? [])
        .sort((a, b) =>
          (a.receivedDateTime ?? "").localeCompare(b.receivedDateTime ?? "")
        )
        .map((m) => formatMessageBody(m, "text"));
      return toJsonResult(messages);
    }
  );

  server.registerTool(
    "list_attachments",
    {
      description: "List attachments on a message (metadata only, without downloading large binary blobs).",
      inputSchema: {
        messageId: z.string().min(1).describe("Outlook message ID"),
      },
    },
    async ({ messageId }) => {
      const data = await graph.request<{ value: unknown[] }>({
        path: `/me/messages/${encodeURIComponent(messageId)}/attachments`,
        query: { $select: "id,name,contentType,size,isInline,lastModifiedDateTime" },
      });
      return toJsonResult(data.value ?? []);
    }
  );

  server.registerTool(
    "get_attachment",
    {
      description:
        "Retrieve a specific attachment. Text-based attachments are decoded to UTF-8; binary attachments return base64 (truncated if > 100 KB).",
      inputSchema: {
        messageId: z.string().min(1).describe("Outlook message ID"),
        attachmentId: z.string().min(1).describe("Attachment ID"),
      },
    },
    async ({ messageId, attachmentId }) => {
      const att = await graph.request<{
        id: string;
        name?: string;
        contentType?: string;
        size?: number;
        contentBytes?: string;
      }>({
        path: `/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`,
      });

      const contentType = att.contentType ?? "";
      const isText =
        contentType.startsWith("text/") ||
        contentType.includes("json") ||
        contentType.includes("xml") ||
        contentType.includes("csv");

      if (att.contentBytes && isText) {
        const binary = atob(att.contentBytes);
        const bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
        const text = new TextDecoder().decode(bytes);
        return toJsonResult({
          id: att.id,
          name: att.name,
          contentType: att.contentType,
          size: att.size,
          text: text.length > 16000 ? `${text.slice(0, 16000)}\n...[truncated]` : text,
        });
      }

      const maxBase64 = 100_000;
      const truncated = Boolean(att.contentBytes && att.contentBytes.length > maxBase64);
      return toJsonResult({
        id: att.id,
        name: att.name,
        contentType: att.contentType,
        size: att.size,
        contentBytes: att.contentBytes
          ? att.contentBytes.slice(0, maxBase64)
          : undefined,
        truncated,
      });
    }
  );

  server.registerTool(
    "create_draft",
    {
      description: "Create a new email draft in the Drafts folder (requires mcp:write).",
      inputSchema: {
        to: z.array(z.string().email()).optional().describe("Recipient email addresses"),
        cc: z.array(z.string().email()).optional().describe("CC email addresses"),
        bcc: z.array(z.string().email()).optional().describe("BCC email addresses"),
        subject: z.string().describe("Email subject"),
        body: z.string().describe("Email body content"),
        bodyType: z.enum(["Text", "HTML"]).optional().describe("Body content type (default: Text)"),
        importance: z.enum(["low", "normal", "high"]).optional().describe("Message importance"),
      },
    },
    async ({ to, cc, bcc, subject, body, bodyType, importance }) => {
      assertWriteScope(grantedScopes);
      const created = await graph.request({
        method: "POST",
        path: "/me/messages",
        body: {
          subject,
          importance: importance ?? "normal",
          body: {
            contentType: bodyType ?? "Text",
            content: body,
          },
          toRecipients: formatRecipients(to),
          ccRecipients: formatRecipients(cc),
          bccRecipients: formatRecipients(bcc),
        },
      });
      return toJsonResult(created);
    }
  );

  server.registerTool(
    "update_draft",
    {
      description: "Update an existing draft email (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Draft message ID"),
        to: z.array(z.string().email()).optional().describe("Updated To recipients"),
        cc: z.array(z.string().email()).optional().describe("Updated CC recipients"),
        bcc: z.array(z.string().email()).optional().describe("Updated BCC recipients"),
        subject: z.string().optional().describe("Updated subject"),
        body: z.string().optional().describe("Updated body"),
        bodyType: z.enum(["Text", "HTML"]).optional().describe("Body content type (default: Text)"),
      },
    },
    async ({ messageId, to, cc, bcc, subject, body, bodyType }) => {
      assertWriteScope(grantedScopes);
      const patch: Record<string, unknown> = {};
      if (subject !== undefined) patch.subject = subject;
      if (body !== undefined) {
        patch.body = { contentType: bodyType ?? "Text", content: body };
      }
      if (to !== undefined) patch.toRecipients = formatRecipients(to);
      if (cc !== undefined) patch.ccRecipients = formatRecipients(cc);
      if (bcc !== undefined) patch.bccRecipients = formatRecipients(bcc);

      const updated = await graph.request({
        method: "PATCH",
        path: `/me/messages/${encodeURIComponent(messageId)}`,
        body: patch,
      });
      return toJsonResult(updated);
    }
  );

  server.registerTool(
    "send_draft",
    {
      description: "Send an existing draft email by message ID (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Draft message ID"),
      },
    },
    async ({ messageId }) => {
      assertWriteScope(grantedScopes);
      const res = await graph.request({
        method: "POST",
        path: `/me/messages/${encodeURIComponent(messageId)}/send`,
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "send_mail",
    {
      description: "Compose and send an email immediately (requires mcp:write).",
      inputSchema: {
        to: z.array(z.string().email()).min(1).describe("Recipient email addresses"),
        cc: z.array(z.string().email()).optional().describe("CC email addresses"),
        bcc: z.array(z.string().email()).optional().describe("BCC email addresses"),
        subject: z.string().describe("Email subject"),
        body: z.string().describe("Email body content"),
        bodyType: z.enum(["Text", "HTML"]).optional().describe("Body content type (default: Text)"),
        saveToSentItems: z.boolean().optional().describe("Save copy in Sent Items (default: true)"),
      },
    },
    async ({ to, cc, bcc, subject, body, bodyType, saveToSentItems }) => {
      assertWriteScope(grantedScopes);
      const res = await graph.request({
        method: "POST",
        path: "/me/sendMail",
        body: {
          message: {
            subject,
            body: {
              contentType: bodyType ?? "Text",
              content: body,
            },
            toRecipients: formatRecipients(to),
            ccRecipients: formatRecipients(cc),
            bccRecipients: formatRecipients(bcc),
          },
          saveToSentItems: saveToSentItems ?? true,
        },
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "reply_message",
    {
      description: "Reply (or reply-all) to an existing email message (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Message ID to reply to"),
        comment: z.string().min(1).describe("Reply text"),
        replyAll: z.boolean().optional().describe("If true, send Reply All (default: false)"),
      },
    },
    async ({ messageId, comment, replyAll }) => {
      assertWriteScope(grantedScopes);
      const action = replyAll ? "replyAll" : "reply";
      const res = await graph.request({
        method: "POST",
        path: `/me/messages/${encodeURIComponent(messageId)}/${action}`,
        body: { comment },
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "forward_message",
    {
      description: "Forward an email message to one or more recipients (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Message ID to forward"),
        to: z.array(z.string().email()).min(1).describe("Recipient email addresses"),
        comment: z.string().optional().describe("Optional introductory note"),
      },
    },
    async ({ messageId, to, comment }) => {
      assertWriteScope(grantedScopes);
      const res = await graph.request({
        method: "POST",
        path: `/me/messages/${encodeURIComponent(messageId)}/forward`,
        body: {
          comment: comment ?? "",
          toRecipients: formatRecipients(to),
        },
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "move_message",
    {
      description:
        "Move an email message to another folder (e.g., 'archive', 'deleteditems', 'inbox', 'junkemail', or a folder ID) (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Message ID to move"),
        destinationId: z.string().min(1).describe("Destination folder ID or well-known name"),
      },
    },
    async ({ messageId, destinationId }) => {
      assertWriteScope(grantedScopes);
      const res = await graph.request({
        method: "POST",
        path: `/me/messages/${encodeURIComponent(messageId)}/move`,
        body: { destinationId },
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "update_message",
    {
      description: "Update message metadata such as read status, flag status, or categories (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Message ID"),
        isRead: z.boolean().optional().describe("Mark read (true) or unread (false)"),
        flagStatus: z
          .enum(["notFlagged", "flagged", "complete"])
          .optional()
          .describe("Set message flag status"),
        categories: z.array(z.string()).optional().describe("Replace categories array"),
      },
    },
    async ({ messageId, isRead, flagStatus, categories }) => {
      assertWriteScope(grantedScopes);
      const patch: Record<string, unknown> = {};
      if (isRead !== undefined) patch.isRead = isRead;
      if (flagStatus !== undefined) patch.flag = { flagStatus };
      if (categories !== undefined) patch.categories = categories;

      const res = await graph.request({
        method: "PATCH",
        path: `/me/messages/${encodeURIComponent(messageId)}`,
        body: patch,
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "delete_message",
    {
      description:
        "Delete an email message. Moves to Deleted Items by default; set permanent=true to permanently delete (requires mcp:write).",
      inputSchema: {
        messageId: z.string().min(1).describe("Message ID"),
        permanent: z.boolean().optional().describe("If true, permanently delete via HTTP DELETE"),
      },
    },
    async ({ messageId, permanent }) => {
      assertWriteScope(grantedScopes);
      if (permanent) {
        const res = await graph.request({
          method: "DELETE",
          path: `/me/messages/${encodeURIComponent(messageId)}`,
        });
        return toJsonResult(res);
      }
      const res = await graph.request({
        method: "POST",
        path: `/me/messages/${encodeURIComponent(messageId)}/move`,
        body: { destinationId: "deleteditems" },
      });
      return toJsonResult(res);
    }
  );

  server.registerTool(
    "graph_request",
    {
      description:
        "Send a scoped Microsoft Graph v1.0 request under /me/* or /$batch for advanced queries or batch operations. Non-GET methods require mcp:write.",
      inputSchema: {
        method: z.enum(["GET", "POST", "PATCH", "PUT", "DELETE"]).optional().describe("HTTP method (default: GET)"),
        path: z.string().min(1).describe("Graph path starting with /me or /$batch"),
        query: z
          .record(z.string(), z.union([z.string(), z.number(), z.boolean()]))
          .optional()
          .describe("Optional query parameters"),
        body: z.unknown().optional().describe("Optional JSON request body"),
        headers: z.record(z.string(), z.string()).optional().describe("Optional extra headers"),
      },
    },
    async ({ method, path, query, body, headers }) => {
      const resolvedMethod = method ?? "GET";
      if (resolvedMethod !== "GET") {
        assertWriteScope(grantedScopes);
      }
      const res = await graph.request({
        method: resolvedMethod,
        path,
        query,
        body,
        headers,
      });
      return toJsonResult(res);
    }
  );

  return server;
}
