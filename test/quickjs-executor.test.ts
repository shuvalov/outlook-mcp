import { describe, expect, it } from "vitest";
import { QuickJsWasmExecutor } from "../src/mcp/quickjs-executor.js";

describe("QuickJsWasmExecutor (Free-tier Code Mode sandbox)", () => {
  it("executes async arrow functions that chain multiple codemode tool calls", async () => {
    const executor = new QuickJsWasmExecutor({ timeoutMs: 5_000 });
    const result = await executor.execute(
      `async () => {
        const folders = await codemode.list_folders();
        const inbox = folders.find(f => f.name === "Inbox");
        const msgs = await codemode.list_messages({ folderId: inbox.id });
        console.log("loaded", msgs.length);
        return { folder: inbox.name, subjects: msgs.map(m => m.subject) };
      }`,
      [
        {
          name: "codemode",
          fns: {
            list_folders: async () => [
              { id: "f1", name: "Inbox" },
              { id: "f2", name: "Archive" },
            ],
            list_messages: async (args: unknown) => {
              const { folderId } = args as { folderId: string };
              return folderId === "f1"
                ? [{ subject: "Flight receipt" }, { subject: "Team sync" }]
                : [];
            },
          },
        },
      ]
    );

    expect(result.error).toBeUndefined();
    expect(result.result).toEqual({
      folder: "Inbox",
      subjects: ["Flight receipt", "Team sync"],
    });
    expect(result.logs).toEqual(["loaded 2"]);
  });

  it("blocks outbound network access (fetch is undefined in QuickJS sandbox)", async () => {
    const executor = new QuickJsWasmExecutor({ timeoutMs: 5_000 });
    const result = await executor.execute(
      `async () => {
        return typeof fetch;
      }`,
      [{ name: "codemode", fns: {} }]
    );

    expect(result.error).toBeUndefined();
    expect(result.result).toBe("undefined");
  });

  it("surfaces host tool errors cleanly inside sandbox try/catch or as ExecuteResult.error", async () => {
    const executor = new QuickJsWasmExecutor({ timeoutMs: 5_000 });
    const caught = await executor.execute(
      `async () => {
        try {
          await codemode.failing_tool();
          return "unreachable";
        } catch (err) {
          return "caught: " + err.message;
        }
      }`,
      [
        {
          name: "codemode",
          fns: {
            failing_tool: async () => {
              throw new Error("Outlook not connected");
            },
          },
        },
      ]
    );
    expect(caught.error).toBeUndefined();
    expect(caught.result).toBe("caught: Outlook not connected");

    const uncaught = await executor.execute(
      `async () => {
        await codemode.failing_tool();
      }`,
      [
        {
          name: "codemode",
          fns: {
            failing_tool: async () => {
              throw new Error("Boom");
            },
          },
        },
      ]
    );
    expect(uncaught.error).toContain("Boom");
  });
});
