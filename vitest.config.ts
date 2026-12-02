import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

export default defineConfig({
  resolve: {
    alias: [
      {
        find: "cloudflare:workers",
        replacement: fileURLToPath(
          new URL("./test/stubs/cloudflare-workers.ts", import.meta.url)
        ),
      },
      {
        find: /^.*\.wasm$/,
        replacement: fileURLToPath(
          new URL("./test/stubs/empty-wasm.ts", import.meta.url)
        ),
      },
    ],
  },
  test: {
    environment: "node",
    include: ["test/**/*.test.ts"],
    server: {
      deps: {
        inline: ["@cloudflare/codemode", "@cloudflare/workers-oauth-provider"],
      },
    },
  },
});
